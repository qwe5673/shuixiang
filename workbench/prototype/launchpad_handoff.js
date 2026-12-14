/* 剪迹 · 启动台工作簿交接与自动类型识别
 * 允许用户在 index.html 启动门户直接拖入或选择 .xlsx 文件：
 * 1. 本地解析表头自动判断属于「视频标注 / 文生图标注 / 文本标注」哪类任务；
 * 2. 通过 IndexedDB 暂存二进制字节流，跳转到对应工作台后自动载入并清除暂存。
 */
(() => {
  'use strict';
  const DB_NAME = 'jianji-launchpad-handoff';
  const STORE_NAME = 'files';
  const KEY = 'pending-workbook';

  function openDb() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => {
        if (!req.result.objectStoreNames.contains(STORE_NAME)) {
          req.result.createObjectStore(STORE_NAME);
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }

  async function savePendingWorkbook(bytes, fileName, media = []) {
    const db = await openDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).put({ bytes, fileName, media, at: Date.now() }, KEY);
      tx.oncomplete = () => { db.close(); resolve(true); };
      tx.onabort = () => { db.close(); reject(tx.error || new Error('本机存储写入中断')); };
    });
  }

  async function consumePendingWorkbook() {
    try {
      const db = await openDb();
      return await new Promise((resolve) => {
        const tx = db.transaction(STORE_NAME, 'readwrite');
        const store = tx.objectStore(STORE_NAME);
        const getReq = store.get(KEY);
        getReq.onsuccess = () => {
          const record = getReq.result;
          store.delete(KEY);
          tx.oncomplete = () => {
            db.close();
            if (record && Date.now() - (record.at || 0) < 120000) resolve(record);
            else resolve(null);
          };
        };
        getReq.onerror = () => { db.close(); resolve(null); };
      });
    } catch {
      return null;
    }
  }

  // 快速读取前几张工作表第1行的文本，自动判断工作台归属
  function detectWorkbookKind(bytes, fileName = '') {
    const lowerName = String(fileName).toLowerCase();
    if (/文生图|t2i|生图|图片标注/.test(lowerName)) return 't2i';
    if (/文本|对话|多轮|单轮|sft|chat/.test(lowerName)) return 'text';
    if (/视频|video/.test(lowerName)) return 'video';

    try {
      if (!window.fflate) return 'video';
      const parts = window.fflate.unzipSync(bytes);
      const parse = (p) => new DOMParser().parseFromString(window.fflate.strFromU8(parts[p]), 'application/xml');
      const strings = parts['xl/sharedStrings.xml']
        ? Array.from(parse('xl/sharedStrings.xml').getElementsByTagNameNS('*', 'si')).map((si) =>
            Array.from(si.getElementsByTagNameNS('*', 't')).map((t) => t.textContent).join(''))
        : [];
      const headers = [];
      for (const path of Object.keys(parts).filter((k) => /^xl\/worksheets\/sheet\d+\.xml$/.test(k)).slice(0, 3)) {
        const doc = parse(path);
        for (const c of Array.from(doc.getElementsByTagNameNS('*', 'c'))) {
          const ref = c.getAttribute('r') || '';
          if (!/^[A-Z]+[12]$/.test(ref)) continue;
          const t = c.getAttribute('t');
          const v = c.getElementsByTagNameNS('*', 'v')[0]?.textContent || '';
          const val = t === 's' ? (strings[Number(v)] || '') : t === 'inlineStr' ? (c.getElementsByTagNameNS('*', 't')[0]?.textContent || '') : v;
          if (val) headers.push(val.trim().toLowerCase());
        }
      }
      const joined = headers.join(' | ');
      if (/图片|正向提示词|负向提示词|美观度|一致性评分|反推提示词|缺陷区域|排序结果|image_url/.test(joined)) return 't2i';
      if (/用户提问|模型回答|参考回答|审核结果|改写回答|舍弃原因|交付response|query/.test(joined)) return 'text';
      return 'video';
    } catch {
      return 'video';
    }
  }

  async function detectAnyFileKind(file) {
    const name = String(file?.name || '');
    if (/\.(srt|vtt)$/i.test(name)) return 'video';
    if (/\.xlsx$/i.test(name)) {
      const bytes = new Uint8Array(await file.arrayBuffer());
      return detectWorkbookKind(bytes, name);
    }
    const lower = name.toLowerCase();
    if (/文生图|t2i|生图|图片|metadata|dpo_ranking/.test(lower)) return 't2i';
    if (/文本|对话|多轮|单轮|sft|messages|sharegpt|alpaca|chat/.test(lower)) return 'text';
    if (/视频|video|subtitle/.test(lower)) return 'video';
    try {
      const head = (await file.slice(0, 8192).text()).toLowerCase();
      if (/"messages"\s*:|"conversations"\s*:|"instruction"\s*:|用户提问|模型回答|审核结果/.test(head)) return 'text';
      if (/"file_name"\s*:|"negative_prompt"\s*:|"aesthetic|美观度|反推提示词|图片/.test(head)) return 't2i';
      if (/"video|start_time|视频|开始时间/.test(head)) return 'video';
    } catch {}
    return 'text';
  }

  const TARGET_PAGES = {
    video: '视频标注工作台.html',
    t2i: '文生图工作台.html',
    text: '文本标注工作台.html',
  };

  window.FramewordsHandoff = {
    savePendingWorkbook,
    consumePendingWorkbook,
    detectWorkbookKind,
    detectAnyFileKind,
    targetPage: (kind) => TARGET_PAGES[kind] || TARGET_PAGES.video,
  };
})();
