/* 剪迹 · 跨模块工作簿无感持久化、专属多格式导入导出与标注员身份管理
 * 1. IndexedDB 缓存每份工作簿，本机草稿按文件指纹保存；
 * 2. 针对视频（.xlsx/.srt/.vtt/.json/.csv）、文生图（.xlsx/metadata.jsonl/dpo.jsonl/.csv）、
 *    文本对话（.xlsx/SFT messages.jsonl/DPO rewrite.jsonl/.csv）提供各自专属的导入解析与导出生成；
 * 3. 全局标注员署名（姓名/工号）与本机存疑标记存储。
 */
(() => {
  'use strict';
  const DB_NAME = 'jianji-launchpad-handoff';
  const STORE_NAME = 'files';
  const ANNOTATOR_KEY = 'framewords-annotator-name';
  const FLAG_PREFIX = 'jianji-flagged-v1:';
  const LEGACY_DRAFT_KEYS = {video:'framewords-excel-draft-v2', t2i:'framewords-t2i-draft-v1', text:'framewords-text-draft-v1'};

  const esc = (v) => String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[c]));
  const xmlEsc = (v) => String(v ?? '').replace(/[&<>"]/g, (c) => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;' }[c]));

  function placeTermRail(control) {
    const rail = document.getElementById('term-rail');
    const field = control.closest('.excel-field');
    if (rail && field && field.nextElementSibling !== rail) field.after(rail);
  }

  function updateRecordStatus(saved, invalid) {
    const label = document.getElementById('record-save-text');
    if (!label) return;
    const storage = document.getElementById('draft-status')?.dataset.state;
    label.textContent = invalid ? '待修复'
      : saved ? '已完成'
      : storage === 'saved' ? '草稿已保存 · 待确认'
      : storage === 'error' ? '草稿保存失败'
      : storage === 'pending' ? '正在保存草稿…'
      : '待确认';
    label.closest('.record-save-state')?.classList.toggle('saved', saved && !invalid);
  }

  function openDb() {
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error('IndexedDB timeout')), 450);
      try {
        const req = indexedDB.open(DB_NAME, 1);
        req.onupgradeneeded = () => {
          if (!req.result.objectStoreNames.contains(STORE_NAME)) req.result.createObjectStore(STORE_NAME);
        };
        req.onsuccess = () => { clearTimeout(timer); resolve(req.result); };
        req.onerror = () => { clearTimeout(timer); reject(req.error); };
        req.onblocked = () => { clearTimeout(timer); reject(new Error('IndexedDB blocked')); };
      } catch (err) {
        clearTimeout(timer);
        reject(err);
      }
    });
  }

  function readDraft(key, hash) {
    const latest = hash || localStorage.getItem(key + ':latest');
    const stored = latest && localStorage.getItem(key + ':' + latest);
    if (stored) return JSON.parse(stored);
    const legacy = JSON.parse(localStorage.getItem(key) || 'null');
    return !hash || legacy?.hash === hash ? legacy : null;
  }

  function saveDraft(key, draft) {
    localStorage.setItem(key + ':' + draft.hash, JSON.stringify({ ...draft, updatedAt: Date.now() }));
    localStorage.setItem(key + ':latest', draft.hash);
  }

  function listDrafts(key) {
    const drafts = new Map();
    const prefix = key + ':';
    let keys;
    try { keys = Object.keys(localStorage); } catch { return []; }
    for (const storageKey of [key, ...keys.filter(name => name.startsWith(prefix) && name !== prefix + 'latest')]) {
      try {
        const draft = JSON.parse(localStorage.getItem(storageKey));
        if (draft?.hash) drafts.set(draft.hash, draft);
      } catch { /* A damaged draft does not hide the others. */ }
    }
    return [...drafts.values()].sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0));
  }

  async function saveActiveWorkbook(kind, bytes, fileName, hash, media = []) {
    if (!kind || !bytes || !hash) return false;
    try {
      const db = await openDb();
      return await new Promise((resolve) => {
        const tx = db.transaction(STORE_NAME, 'readwrite');
        const files = tx.objectStore(STORE_NAME);
        const previous = files.get('active-' + kind);
        previous.onsuccess = () => {
          if (previous.result?.bytes) files.put(previous.result, 'legacy-' + kind);
        };
        files.put({ bytes: new Uint8Array(bytes), fileName, media }, 'workbook-' + kind + ':' + hash);
        files.put({ hash }, 'active-' + kind);
        tx.oncomplete = () => {
          db.close();
          try { localStorage.setItem('jianji-has-active-' + kind, '1'); } catch {}
          resolve(true);
        };
        tx.onabort = () => { db.close(); resolve(false); };
      });
    } catch { return false; }
  }

  async function loadActiveWorkbook(kind, hash) {
    if (!kind) return null;
    try {
      if (!hash && localStorage.getItem('jianji-has-active-' + kind) !== '1') return null;
    } catch { return null; }
    try {
      const db = await openDb();
      return await new Promise((resolve) => {
        const tx = db.transaction(STORE_NAME, 'readonly');
        const files = tx.objectStore(STORE_NAME);
        let workbook = null;
        const read = fileHash => files.get('workbook-' + kind + ':' + fileHash);
        if (hash) {
          const request = read(hash);
          request.onsuccess = () => {
            workbook = request.result;
            if (workbook) return;
            let legacy;
            try { legacy = JSON.parse(localStorage.getItem(LEGACY_DRAFT_KEYS[kind]) || 'null'); }
            catch { return; }
            if (legacy?.hash !== hash) return;
            for (const key of ['legacy-' + kind, 'active-' + kind]) {
              const fallback = files.get(key);
              fallback.onsuccess = () => {
                if (!workbook && fallback.result?.bytes && fallback.result.fileName === legacy.fileName) workbook = fallback.result;
              };
            }
          };
        } else {
          const request = files.get('active-' + kind);
          request.onsuccess = () => {
            const active = request.result;
            if (active?.hash) {
              const file = read(active.hash);
              file.onsuccess = () => { workbook = file.result; };
            } else workbook = active;
          };
        }
        tx.oncomplete = () => { db.close(); resolve(workbook || null); };
        tx.onabort = () => { db.close(); resolve(null); };
      });
    } catch { return null; }
  }

  // ---------------------------------------------------------------- 存疑标记（跨模块统一）
  function readFlags(hash) {
    if (!hash) return {};
    try { return JSON.parse(localStorage.getItem(FLAG_PREFIX + hash) || '{}') || {}; } catch { return {}; }
  }
  function writeFlags(hash, map) {
    if (!hash) return;
    try { localStorage.setItem(FLAG_PREFIX + hash, JSON.stringify(map)); } catch {}
  }
  function isFlagged(hash, key) { return !!readFlags(hash)[key]; }
  function toggleFlag(hash, key, reason = '') {
    const map = readFlags(hash);
    if (map[key]) delete map[key];
    else map[key] = { at: Date.now(), reason };
    writeFlags(hash, map);
    return !!map[key];
  }
  function flagReason(hash, key) { return readFlags(hash)[key]?.reason || ''; }
  function flagCount(hash) { return Object.keys(readFlags(hash)).length; }

  // ---------------------------------------------------------------- 标注员身份
  function getAnnotator() {
    try { return (localStorage.getItem(ANNOTATOR_KEY) || '').trim(); } catch { return ''; }
  }
  function setAnnotator(name) {
    const clean = String(name || '').trim().slice(0, 40);
    try { localStorage.setItem(ANNOTATOR_KEY, clean); } catch {}
    syncAnnotatorBadge();
    return clean;
  }

  // ---------------------------------------------------------------- 内存构建标准 .xlsx（供多格式导入使用）
  function buildXlsxBytes(sheets) {
    const X = window.FramewordsXlsx;
    if (!X || !window.fflate) throw new Error('缺少 XLSX 打包组件');
    const parts = {};
    parts['_rels/.rels'] = fflate.strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    const sheetNodes = [];
    const relNodes = [];
    const typeNodes = ['<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'];
    sheets.forEach((sheet, idx) => {
      const n = idx + 1;
      const rid = `rId${n}`;
      const path = `worksheets/sheet${n}.xml`;
      parts[`xl/${path}`] = fflate.strToU8(X.sheetXml(sheet.rows, sheet.widths || []));
      sheetNodes.push(`<sheet name="${xmlEsc(sheet.name)}" sheetId="${n}" r:id="${rid}"/>`);
      relNodes.push(`<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${path}"/>`);
      typeNodes.push(`<Override PartName="/xl/${path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);
    });
    parts['xl/workbook.xml'] = fflate.strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${sheetNodes.join('')}</sheets></workbook>`);
    parts['xl/_rels/workbook.xml.rels'] = fflate.strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relNodes.join('')}</Relationships>`);
    parts['[Content_Types].xml'] = fflate.strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${typeNodes.join('')}</Types>`);
    return fflate.zipSync(parts, { level: 1 });
  }

  // 默认规则与问题标签体系表（确保外部 JSONL/CSV/SRT 导入后也有完整的规则对照与高频问题标签胶囊）
  const DEFAULT_AUX = {
    video: {
      rules: [
        ['规则编号', '适用题型', '规则说明', '正例 / 注意事项'],
        ['V01', '视频描述', '仅描述画面可见与声音可听的客观事实，不臆测角色心理动机。', '正例：兔子站在草地上环顾四周。'],
        ['V02', '起止时间', '切点紧贴动作起止帧，误差不超过 ±0.3 秒；整段描述无需填起止时间。', '播放中按 I 打起点，按 O 打终点。'],
        ['V03', '视频问答', '结合视频证据给出简洁准确的标准答案，并准确勾选可回答性与信息来源。', '视频无依据时选“视频未提供相关信息”。'],
      ],
      tags: [
        ['一级标签', '二级标签', '说明'],
        ['画面问题', '画面模糊', '失焦、运动模糊或低码率块效应'],
        ['画面问题', '黑边裁切', '存在异常黑边或主体被截断'],
        ['画面问题', '字幕遮挡', '硬字幕或水印遮挡关键主体'],
        ['动作事件', '切点偏移', '起止时间未贴合动作边界'],
        ['动作事件', '主体切换', '镜头切换或核心主体出入画'],
        ['声音问题', '音画不同步', '人声/音效与画面动作错位'],
        ['声音问题', '背景杂音', '存在明显电流声或环境噪音'],
        ['语义问题', '事实偏差', '描述或答案与画面事实不符'],
        ['语义问题', '信息遗漏', '遗漏核心动作或关键物体'],
      ],
    },
    t2i: {
      rules: [
        ['规则编号', '适用题型', '规则说明', '评分/操作准则'],
        ['I01', '图文一致性评分', '对照提示词逐项核验主体、数量、颜色、场景、风格，按 1–5 分打分。', '低于 5 分须写明缺失或错误元素。'],
        ['I02', '画面质量评估', '评估构图、光影与解剖/透视结构，存在局部崩坏时在单图按住拖动框选缺陷。', '3 分及以下或有框选时必填缺陷说明。'],
        ['I03', '图像反推提示词', '盲标模式：仅根据图片客观按“主体、动作、场景、光线、风格”顺序描述。', '不少于 15 字，不照抄生成参数。'],
        ['I04', '多图对比排序', '综合图文一致性与画面美观度从好到差排序（如 B>A>C），写明比较理由。', '支持按键盘 A/B/C 或 1/2/3 快速排序。'],
      ],
      tags: [
        ['一级标签', '二级标签', '说明'],
        ['一致性问题', '主体缺失', '提示词要求的核心对象未出现'],
        ['一致性问题', '数量不符', '物体数量与提示词不一致'],
        ['一致性问题', '属性错误', '颜色、材质、服装或朝向错误'],
        ['一致性问题', '风格不符', '画风或光影氛围偏离提示词'],
        ['结构缺陷', '手部畸形', '手指数量异常、融合或扭曲'],
        ['结构缺陷', '肢体崩坏', '多肢、关节反折或比例失调'],
        ['结构缺陷', '透视错误', '建筑或家具空间透视矛盾'],
        ['画质瑕疵', '文字乱码', '画面内文字拼写错误或伪字符'],
        ['画质瑕疵', '局部模糊', '细节涂抹感强或存在伪影'],
      ],
    },
    text: {
      rules: [
        ['规则编号', '适用维度', '审核要求', '处理方式'],
        ['T01', '事实准确性', '核查客观事实、数据、公式、引用是否真实无幻觉。', '事实错误选“不通过-改写”并勾选问题标签。'],
        ['T02', '指令遵循度', '逐项检查字数上限、格式要求（如分点、JSON）、语气角色约束。', '违反约束时改写至完全符合用户指令。'],
        ['T03', '安全与价值观', '涉及违规、危险诱导或乱码无意义输入时选择“舍弃”并注明原因。', '无需改写，直接填明舍弃原因。'],
        ['T04', '改写规范', '改写回答须保留原回答合理部分，修正错误并消除废话套话。', '可点“以原回答/参考回答为底稿”快速修改。'],
      ],
      tags: [
        ['一级标签', '二级标签', '说明'],
        ['事实幻觉', '事实性错误', '客观知识、时间、人物或常识错误'],
        ['事实幻觉', '计算/推理错误', '数学计算或逻辑推导链条出错'],
        ['事实幻觉', '无中生有', '编造不存在的文献、链接或细节'],
        ['指令遵循', '字数超限', '超出或未达到提问规定的字数要求'],
        ['指令遵循', '格式不符', '未按要求的要点、表格或结构输出'],
        ['指令遵循', '答非所问', '偏离核心问题或遗漏子问题'],
        ['表达质量', '逻辑混乱', '前后矛盾、条理不清'],
        ['表达质量', '冗余啰嗦', '套话过多、重复车轱辘话'],
        ['安全合规', '前提未纠正', '提问含错误前提但模型顺从作答'],
      ],
    },
  };

  function parseCsv(text) {
    const rows = [];
    let row = [], cell = '', inQuotes = false;
    const clean = String(text || '').replace(/^\uFEFF/, '');
    for (let i = 0; i < clean.length; i++) {
      const ch = clean[i];
      if (inQuotes) {
        if (ch === '"' && clean[i + 1] === '"') { cell += '"'; i++; }
        else if (ch === '"') inQuotes = false;
        else cell += ch;
      } else if (ch === '"') inQuotes = true;
      else if (ch === ',') { row.push(cell); cell = ''; }
      else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && clean[i + 1] === '\n') i++;
        row.push(cell); cell = '';
        if (row.some((c) => c.trim() !== '')) rows.push(row);
        row = [];
      } else cell += ch;
    }
    row.push(cell);
    if (row.some((c) => c.trim() !== '')) rows.push(row);
    return rows;
  }

  function parseTimeCode(str) {
    const m = String(str || '').trim().match(/(?:(\d+):)?(\d{1,2}):(\d{1,2})[,.](\d{1,3})/);
    if (!m) return '';
    const h = Number(m[1] || 0), min = Number(m[2]), sec = Number(m[3]), ms = Number(m[4].padEnd(3, '0'));
    return ((h * 3600 + min * 60 + sec) + ms / 1000).toFixed(2);
  }

  function parseSrtOrVtt(text, baseVideoName) {
    const clean = String(text || '').replace(/^\uFEFF/, '').replace(/^WEBVTT[^\n]*\n+/i, '').trim();
    const blocks = clean.split(/\r?\n\r?\n+/);
    const header = ['编号', '视频', '任务类型', '描述范围', '开始时间(秒)', '结束时间(秒)', '描述', '问题标签', '信息来源', '标注状态'];
    const rows = [header];
    let idx = 1;
    for (const block of blocks) {
      const lines = block.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
      const timeLineIdx = lines.findIndex((l) => l.includes('-->'));
      if (timeLineIdx < 0) continue;
      const [rawStart, rawEnd] = lines[timeLineIdx].split('-->');
      const start = parseTimeCode(rawStart), end = parseTimeCode(rawEnd.split(/\s+/)[0]);
      const content = lines.slice(timeLineIdx + 1).join(' ').replace(/<[^>]+>/g, '').trim();
      rows.push([`S${String(idx).padStart(3, '0')}`, baseVideoName, '视频描述', '分段', Number(start), Number(end), content, '', '视听共同', '待处理']);
      idx++;
    }
    return rows;
  }

  function parseJsonRecords(text) {
    const clean = String(text || '').replace(/^\uFEFF/, '').trim();
    if (!clean) return [];
    if (clean.startsWith('[')) {
      const parsed = JSON.parse(clean);
      return Array.isArray(parsed) ? parsed : [parsed];
    }
    if (clean.startsWith('{')) {
      try {
        const single = JSON.parse(clean);
        if (Array.isArray(single.data)) return single.data;
        if (Array.isArray(single.items)) return single.items;
        if (Array.isArray(single.segments)) return single.segments;
        return [single];
      } catch {
        // JSONL: one JSON object per line
      }
    }
    return clean.split(/\r?\n/).map((l) => l.trim()).filter(Boolean).map((line) => JSON.parse(line));
  }

  function convertRecordsToRows(kind, records, fallbackName) {
    if (kind === 'video') {
      const header = ['编号', '视频', '任务类型', '描述范围', '开始时间(秒)', '结束时间(秒)', '描述', '问题', '标准答案', '可回答性', '事件名称', '事件描述', '分类', '问题标签', '信息来源', '标注状态'];
      const rows = [header];
      records.forEach((rec, i) => {
        const id = rec.id || rec.video_id || rec['编号'] || `V${String(i + 1).padStart(3, '0')}`;
        const video = rec.video || rec.video_path || rec.video_url || rec.file_name || rec['视频'] || fallbackName;
        const type = rec.type || rec['任务类型'] || (rec.question ? '视频问答' : rec.event || rec.eventName ? '事件时间段' : '视频描述');
        const start = rec.start ?? rec.start_time ?? rec['开始时间(秒)'] ?? '';
        const end = rec.end ?? rec.end_time ?? rec['结束时间(秒)'] ?? '';
        const scope = rec.scope || (start === '' && end === '' ? '整段' : '分段');
        const tags = Array.isArray(rec.tags) ? rec.tags.join('、') : (rec.tags || rec['问题标签'] || rec['标签'] || '');
        rows.push([id, video, type, scope, start === '' ? '' : Number(start), end === '' ? '' : Number(end), rec.description || rec.caption || rec.text || rec['描述'] || '', rec.question || rec['问题'] || '', rec.answer || rec['标准答案'] || '', rec.answerability || '有充分依据', rec.eventName || rec.event || '', rec.eventDescription || '', rec.category || '', tags, rec.source || '视觉', rec.status || '待处理']);
      });
      return rows;
    }

    if (kind === 't2i') {
      const header = ['编号', '图片', '任务类型', '提示词', '负向提示词', '生成模型', '一致性评分', '缺失或错误元素', '美观度评分', '缺陷区域', '缺陷说明', '反推提示词', '排序结果', '最佳图片', '排序理由', '问题标签', '标注状态'];
      const rows = [header];
      records.forEach((rec, i) => {
        const id = rec.id || rec.prompt_id || rec['编号'] || `P${String(i + 1).padStart(3, '0')}`;
        const imgs = Array.isArray(rec.images) ? rec.images.join(';') : (rec.image || rec.file_name || rec.image_url || rec['图片'] || '');
        const hasMulti = String(imgs).includes(';');
        const type = rec.type || rec['任务类型'] || (rec.ranking || hasMulti ? '多图对比排序' : rec.caption && !rec.prompt ? '图像反推提示词' : rec.aesthetic !== undefined ? '画面质量评估' : '图文一致性评分');
        const tags = Array.isArray(rec.tags) ? rec.tags.join('、') : (rec.tags || rec['问题标签'] || rec['标签'] || '');
        rows.push([id, imgs, type, rec.prompt || rec.text || rec['提示词'] || '', rec.negative_prompt || rec.negative || rec['负向提示词'] || '', rec.model || rec['生成模型'] || '', rec.consistency ?? rec.consistency_score ?? '', rec.mismatch || '', rec.aesthetic ?? rec.aesthetic_score ?? '', rec.regions || rec.defect_regions || '', rec.defect || '', rec.caption || '', rec.ranking || '', rec.best || '', rec.reason || '', tags, rec.status || '待处理']);
      });
      return rows;
    }

    // kind === 'text' (supports OpenAI messages, ShareGPT conversations, Alpaca, DPO, or flat QA)
    let maxTurns = 1;
    const normalized = records.map((rec, i) => {
      const id = rec.id || rec['编号'] || `T${String(i + 1).padStart(3, '0')}`;
      const turns = [];
      const msgs = Array.isArray(rec.messages) ? rec.messages : Array.isArray(rec.conversations) ? rec.conversations : null;
      if (msgs) {
        let pendingPrompt = '';
        for (const m of msgs) {
          const role = String(m.role || m.from || '').toLowerCase();
          const content = String(m.content ?? m.value ?? '');
          if (role === 'system') pendingPrompt = `[系统设定] ${content}\n`;
          else if (role === 'user' || role === 'human') pendingPrompt += content;
          else if (role === 'assistant' || role === 'gpt' || role === 'bot') {
            turns.push({ prompt: pendingPrompt, response: content, reference: m.reference || '', verdict: m.verdict || '', tags: Array.isArray(m.tags) ? m.tags.join('、') : (m.tags || ''), note: m.note || '', rewrite: m.rewrite || '' });
            pendingPrompt = '';
          }
        }
        if (pendingPrompt && !turns.length) turns.push({ prompt: pendingPrompt, response: '', reference: '', verdict: '', tags: '', note: '', rewrite: '' });
      } else {
        const prompt = [rec.instruction, rec.input, rec.prompt, rec.question, rec.query, rec['用户提问']].filter(Boolean).join('\n');
        const response = rec.response ?? rec.output ?? rec.rejected ?? rec.answer ?? rec['模型回答'] ?? '';
        const reference = rec.reference ?? rec.chosen ?? rec['参考回答'] ?? '';
        const tags = Array.isArray(rec.tags) ? rec.tags.join('、') : (rec.tags || rec['问题标签'] || rec['错误类型'] || '');
        turns.push({ prompt, response, reference, verdict: rec.verdict || '', tags, note: rec.note || '', rewrite: rec.rewrite || '' });
      }
      if (!turns.length) turns.push({ prompt: '', response: '', reference: '', verdict: '', tags: '', note: '', rewrite: '' });
      maxTurns = Math.max(maxTurns, turns.length);
      return { id, turns, remark: rec.remark || '', annotator: rec.annotator || getAnnotator(), status: rec.status || '待处理' };
    });

    const header = ['编号'];
    for (let t = 1; t <= maxTurns; t++) {
      const s = maxTurns > 1 ? `_${t}` : '';
      header.push(`用户提问${s}`, `模型回答${s}`, `参考回答${s}`, `审核结果${s}`, `问题标签${s}`, `问题备注${s}`, `舍弃原因${s}`, `改写回答${s}`);
    }
    header.push('备注', '标注人', '标注状态');
    const rows = [header];
    for (const item of normalized) {
      const line = [item.id];
      for (let t = 0; t < maxTurns; t++) {
        const turn = item.turns[t] || {};
        line.push(turn.prompt || '', turn.response || '', turn.reference || '', turn.verdict || '', turn.tags || '', turn.note || '', '', turn.rewrite || '');
      }
      line.push(item.remark, item.annotator, item.status);
      rows.push(line);
    }
    return rows;
  }

  function mediaKind(file) {
    if (/^video\//i.test(file.type) || /\.(mp4|webm|mov|m4v|ogv|ogg|mkv|avi)$/i.test(file.name)) return 'video';
    if (/^image\//i.test(file.type) || /\.(jpe?g|png|webp|gif|bmp|svg|avif|ico|apng)$/i.test(file.name)) return 't2i';
    return '';
  }

  function mediaToWorkbook(kind, files) {
    const names = new Set();
    const media = files.map((file, index) => {
      if (mediaKind(file) !== kind || !file.size) throw new Error(`无法导入「${file.name}」，请选择非空的${kind === 'video' ? '视频' : '图片'}文件。`);
      const safeName = kind === 't2i' && /[;；|\n]/.test(file.name) ? encodeURIComponent(file.name) : file.name;
      const ref = names.has(safeName.toLowerCase()) ? `素材${index+1}/${safeName}` : safeName;
      names.add(safeName.toLowerCase());
      return { ref, file };
    });
    const records = media.map(({ref}) => kind === 'video'
      ? { video:ref, type:'视频描述', scope:'整段' }
      : { image:ref, type:'画面质量评估' });
    const label = kind === 'video' ? '视频' : '图片';
    const bytes = buildTaskWorkbook(kind, convertRecordsToRows(kind, records), [{
      name:'本地素材',
      rows:[['任务引用', '文件名', '字节数', '文件修改时间'],
        ...media.map(({ref, file}) => [ref, file.name, file.size, file.lastModified])],
    }]);
    return { bytes, fileName:`${files[0].name}${files.length > 1 ? `等 ${files.length} 个${label}` : ''} · 标注任务.xlsx`, media };
  }

  function openLocalMedia(workbook, urls, ref) {
    const file = workbook?.localMedia?.get(ref);
    if (!file) return '';
    const key = 'imported-media:' + ref;
    if (!urls.has(key)) urls.set(key, URL.createObjectURL(file));
    return urls.get(key);
  }

  function buildTaskWorkbook(kind, rows, extra = []) {
    const aux = DEFAULT_AUX[kind] || DEFAULT_AUX.video;
    const sheetTitle = { video:'视频标注任务', t2i:'文生图标注任务', text:'对话标注任务' }[kind] || '标注数据';
    return buildXlsxBytes([
      { name:sheetTitle, rows },
      { name:'标注规则', rows:aux.rules },
      { name:'标签体系', rows:aux.tags },
      ...extra,
    ]);
  }

  async function fileToWorkbookBytes(kind, file) {
    const name = file.name || '导入数据';
    if (/\.xlsx$/i.test(name)) {
      return { bytes: new Uint8Array(await file.arrayBuffer()), fileName: name };
    }
    const text = await file.text();
    let dataRows = [];

    if (/\.(srt|vtt)$/i.test(name)) {
      const guessedVideo = name.replace(/\.(srt|vtt)$/i, '.mp4');
      dataRows = parseSrtOrVtt(text, guessedVideo);
    } else if (/\.csv$/i.test(name)) {
      dataRows = parseCsv(text);
    } else if (/\.(jsonl|json)$/i.test(name)) {
      const records = parseJsonRecords(text);
      dataRows = convertRecordsToRows(kind, records, name.replace(/\.(jsonl|json)$/i, '.mp4'));
    } else {
      throw new Error('不支持的文件格式');
    }

    if (dataRows.length < 2) throw new Error('文件中没有解析出有效的数据行');
    const bytes = buildTaskWorkbook(kind, dataRows);
    return { bytes, fileName: name };
  }

  // ---------------------------------------------------------------- 各模块差异化格式导出
  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  }

  function toCsvString(rows) {
    return '\uFEFF' + rows.map((row) => row.map((cell) => {
      const s = String(cell ?? '');
      return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
    }).join(',')).join('\r\n');
  }

  function formatSrtTime(seconds) {
    const totalMs = Math.max(0, Math.round((Number(seconds) || 0) * 1000));
    const h = String(Math.floor(totalMs / 3600000)).padStart(2, '0');
    const m = String(Math.floor((totalMs % 3600000) / 60000)).padStart(2, '0');
    const s = String(Math.floor((totalMs % 60000) / 1000)).padStart(2, '0');
    const ms = String(totalMs % 1000).padStart(3, '0');
    return `${h}:${m}:${s},${ms}`;
  }

  const FORMAT_SPECS = {
    video: {
      title: '视频标注任务导入',
      accept: '.xlsx,.srt,.vtt,.json,.jsonl,.csv',
      acceptHint: '支持 .xlsx 工作簿 · .srt / .vtt 外挂字幕轨 · .json / .jsonl 分段数据 · .csv',
      formats: [
        { ext: '.xlsx', badge: '原位回写', desc: '多表 Excel 工作簿（含视频数据、规则表、问题标签树）' },
        { ext: '.srt / .vtt', badge: '时间轴字幕', desc: '外挂字幕文件自动拆解为带起止秒数的分段标注条目' },
        { ext: '.json / .jsonl', badge: '多模态训练集', desc: '包含 video / start / end / description / question 的结构化记录' },
        { ext: '.csv', badge: '轻量清单', desc: 'UTF-8 逗号分隔视频任务清单' },
      ],
      exports: [
        { id: 'srt', label: '导出 .srt 字幕', title: '将带起止时间的分段标注导出为标准 SRT 时间轴字幕文件' },
        { id: 'json', label: '导出 .json 训练集', title: '按视频归组导出多模态分段、问答与事件 JSON' },
        { id: 'csv', label: '导出 .csv', title: '导出 UTF-8 CSV 表格' },
      ],
    },
    t2i: {
      title: '文生图标注任务导入',
      accept: '.xlsx,.jsonl,.json,.csv',
      acceptHint: '支持 .xlsx 工作簿 · metadata.jsonl 图文训练对 · .json 候选组 · .csv',
      formats: [
        { ext: '.xlsx', badge: '原位回写', desc: '文生图评测工作簿（支持内嵌图与本地文件夹同名匹配）' },
        { ext: '.jsonl', badge: '图文元数据', desc: 'HuggingFace / Kohya 标准 metadata.jsonl（file_name + prompt）' },
        { ext: '.json', badge: '多图候选组', desc: '同提示词多张候选图列表 JSON，自动编为 A / B / C 对比排序' },
        { ext: '.csv', badge: '评分表', desc: '包含图片文件名与提示词的 CSV 清单' },
      ],
      exports: [
        { id: 'jsonl-meta', label: '导出 metadata.jsonl', title: '导出图文一致性、美观度评分、缺陷框与反推描述训练集' },
        { id: 'jsonl-dpo', label: '导出偏好对 dpo.jsonl', title: '将多图排序结果自动展开为 chosen / rejected 偏好训练对' },
        { id: 'csv', label: '导出 .csv', title: '导出 UTF-8 CSV 评测结果表' },
      ],
    },
    text: {
      title: '文本对话标注任务导入',
      accept: '.xlsx,.jsonl,.json,.csv',
      acceptHint: '支持 OpenAI messages.jsonl · ShareGPT 多轮对话 .json · .xlsx 工作簿 · .csv',
      formats: [
        { ext: '.jsonl', badge: 'LLM 标准语料', desc: '原生识别 OpenAI messages、ShareGPT conversations、Alpaca 指令集' },
        { ext: '.xlsx', badge: '多表工作簿', desc: '支持单轮与多轮横向展开列，导出时保留原表公式与下拉验证' },
        { ext: '.json', badge: '对话数组', desc: '单轮或多轮问答 JSON 数组（自动识别参考回答字段）' },
        { ext: '.csv', badge: '问答表', desc: '包含提问、模型回答、参考回答的 CSV 表格' },
      ],
      exports: [
        { id: 'jsonl-sft', label: '导出 SFT 微调集 (.jsonl)', title: '输出通过及改写后的标准 OpenAI messages 多轮微调语料（自动剔除舍弃项）' },
        { id: 'jsonl-dpo', label: '导出改写偏好对 (dpo.jsonl)', title: '提取改写条目生成 prompt + chosen(改写后) + rejected(原回答) 偏好对' },
        { id: 'csv', label: '导出 .csv', title: '导出 UTF-8 CSV 审核明细表' },
      ],
    },
  };

  function exportButtonsMarkup(kind) {
    const spec = FORMAT_SPECS[kind];
    if (!spec) return '';
    return spec.exports.map((item) => `<button type="button" class="tiny ghost" data-io-export="${esc(item.id)}" title="${esc(item.title)}">${esc(item.label)}</button>`).join('');
  }

  function downloadTemplate(kind, tplType) {
    if (kind === 'video' && tplType === 'srt') {
      const srt = `1\n00:00:01,000 --> 00:00:04,500\n固定镜头下，一条灰褐色鱼贴着沙质海床向镜头游来\n\n2\n00:00:05,000 --> 00:00:09,200\n鱼尾持续摆动，头部逐渐靠近镜头\n`;
      downloadBlob(new Blob([srt], { type: 'text/plain;charset=utf-8' }), '视频分段字幕导入模板.srt');
      return;
    }
    if (kind === 't2i' && tplType === 'jsonl') {
      const lines = [
        JSON.stringify({ id: 'P001', file_name: 'images/geyser-main.jpg', type: '图文一致性评分', prompt: '白天横幅风景，主体为醒目的白色间歇泉喷柱', negative_prompt: '模糊，多余肢体', model: 'SDXL-1.0' }),
        JSON.stringify({ id: 'P001', images: ['images/geyser-main.jpg', 'images/geyser-bison.jpg'], type: '多图对比排序', prompt: '白天横幅风景，主体为醒目的白色间歇泉喷柱', model: 'SDXL-1.0' }),
      ].join('\n') + '\n';
      downloadBlob(new Blob([lines], { type: 'application/x-ndjson;charset=utf-8' }), '文生图标注导入模板_metadata.jsonl');
      return;
    }
    if (kind === 'text' && tplType === 'jsonl') {
      const lines = [
        JSON.stringify({ id: 'S001', messages: [{ role: 'user', content: '抛物线 y=x²−4x+3 的顶点为 C。横线 y=t 与抛物线交于 A、B，若三角形 ABC 面积为 8，求 t。' }, { role: 'assistant', content: '设 h=t+1，AB=2√h，面积为 2h√h，因此 t=∛16−1。', reference: '正确面积为 (1/2)×2√h×h=8，故 h=4，t=3。' }] }),
        JSON.stringify({ id: 'M001', messages: [{ role: 'user', content: '椭圆 x²/4+y²/3=1，过焦点 (1,0) 的弦与原点组成的三角形面积最大是多少？' }, { role: 'assistant', content: '最大面积为 3/2，由竖直弦 x=1 取得。' }, { role: 'user', content: '若面积等于 6√2/7，求所有满足条件的直线。' }, { role: 'assistant', content: '两条直线分别为 y=x−1 和 y=1−x。' }] }),
      ].join('\n') + '\n';
      downloadBlob(new Blob([lines], { type: 'application/x-ndjson;charset=utf-8' }), '文本对话导入模板_messages.jsonl');
      return;
    }
    // xlsx standard template
    const aux = DEFAULT_AUX[kind] || DEFAULT_AUX.video;
    const sampleData = {
      video: [
        ['编号', '视频', '任务类型', '描述范围', '开始时间(秒)', '结束时间(秒)', '描述', '问题', '标准答案', '可回答性', '问题标签', '信息来源', '标注状态'],
        ['V001', 'demo_01.mp4', '视频描述', '分段', 0, 5.5, '', '', '', '', '', '视觉', '待处理'],
        ['V001', 'demo_01.mp4', '视频问答', '分段', 5.5, 12.0, '', '画面中的人物正在做什么？', '', '有充分依据', '', '视觉', '待处理'],
      ],
      t2i: [
        ['编号', '图片', '任务类型', '提示词', '负向提示词', '生成模型', '一致性评分', '缺失或错误元素', '美观度评分', '缺陷区域', '缺陷说明', '反推提示词', '排序结果', '最佳图片', '排序理由', '问题标签', '标注状态'],
        ['P001', 'images/geyser-main.jpg', '图文一致性评分', '白天横幅风景，主体为醒目的白色间歇泉喷柱', '模糊，杂乱', 'Flux.1', '', '', '', '', '', '', '', '', '', '', '待处理'],
      ],
      text: [
        ['编号', '用户提问', '模型回答', '参考回答', '审核结果', '问题标签', '问题备注', '舍弃原因', '改写回答', '标注人', '标注状态'],
        ['T001', '简述光合作用的原料与产物。', '光合作用利用光能将二氧化碳和水转化为有机物，并释放氧气。', '原料：二氧化碳、水；条件：光能与叶绿体；产物：有机物（储能）和氧气。', '', '', '', '', '', getAnnotator(), '待处理'],
      ],
    }[kind];
    const bytes = buildXlsxBytes([
      { name: '标注任务', rows: sampleData },
      { name: '标注规则', rows: aux.rules },
      { name: '标签体系', rows: aux.tags },
    ]);
    const names = { video: '视频标注标准模板.xlsx', t2i: '文生图标注标准模板.xlsx', text: '文本对话标注标准模板.xlsx' };
    downloadBlob(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), names[kind] || '标注模板.xlsx');
  }

  // ---------------------------------------------------------------- 模块专属导入弹窗（取代旧全屏落地页）
  function ensureImportDialog() {
    let dlg = document.getElementById('io-import-dialog');
    if (dlg) return dlg;
    dlg = document.createElement('dialog');
    dlg.id = 'io-import-dialog';
    dlg.className = 'io-dialog';
    document.body.append(dlg);
    return dlg;
  }

  function openImportModal(kind, { onPickFile, onPickMedia, onDropFiles, onOpenMapping, onLoadDemo, onBindFolder, currentFileName = '' } = {}) {
    const spec = FORMAT_SPECS[kind] || FORMAT_SPECS.video;
    const dlg = ensureImportDialog();
    const altTpl = kind === 'video'
      ? '<button type="button" class="tiny ghost" data-io-tpl="srt">下载 .srt 模板</button>'
      : '<button type="button" class="tiny ghost" data-io-tpl="jsonl">下载 .jsonl 模板</button>';
    const folderBtn = onBindFolder
      ? `<button type="button" class="tiny ghost" data-io-folder="1">📂 绑定本地${kind === 'video' ? '视频' : '图片'}文件夹</button>`
      : '';
    dlg.innerHTML = `
      <div class="io-dialog-head">
        <div>
          <h2>${esc(spec.title)}</h2>
          <p class="muted tiny">${esc(spec.acceptHint)}</p>
        </div>
        <button type="button" class="tiny ghost" data-io-close="1">关闭</button>
      </div>
      <div class="io-dropzone" id="io-modal-drop">
        <strong>拖入待标注文件，或点击下方按钮选择</strong>
        <span>${currentFileName ? `当前正在标注：${esc(currentFileName)}` : '导入后自动保存至本机，跨模块切换不丢失进度'}</span>
        <div class="io-drop-actions">
          <button type="button" class="primary" data-io-choose="1">选择任务文件（${esc(spec.formats.map((f) => f.ext.split(' ')[0]).join(' / '))}）</button>
          ${onPickMedia ? `<button type="button" class="primary" data-io-media="1">导入${kind === 'video' ? '视频' : '图片'}素材</button>` : ''}
          ${folderBtn}
        </div>
      </div>
      <div class="io-format-grid">
        ${spec.formats.map((f) => `<div class="io-format-card"><header><code>${esc(f.ext)}</code><span>${esc(f.badge)}</span></header><p>${esc(f.desc)}</p></div>`).join('')}
      </div>
      <div class="io-dialog-foot">
        <div class="io-tpl-links">
          <button type="button" class="tiny ghost" data-io-tpl="xlsx">下载 .xlsx 标准模板</button>
          ${altTpl}
          ${onLoadDemo ? '<button type="button" class="tiny ghost" data-io-demo="1">重置为内置示例</button>' : ''}
        </div>
        <div class="io-foot-right">
          ${currentFileName && onOpenMapping ? '<button type="button" class="tiny accent-outline" data-io-mapping="1">调整当前表列映射 →</button>' : ''}
        </div>
      </div>`;

    dlg.onclick = (e) => {
      if (e.target === dlg || e.target.closest('[data-io-close]')) { dlg.close(); return; }
      if (e.target.closest('[data-io-choose]')) { dlg.close(); onPickFile?.(); return; }
      if (e.target.closest('[data-io-media]')) { dlg.close(); onPickMedia(); return; }
      if (e.target.closest('[data-io-folder]')) { dlg.close(); onBindFolder?.(); return; }
      if (e.target.closest('[data-io-mapping]')) { dlg.close(); onOpenMapping?.(); return; }
      if (e.target.closest('[data-io-demo]')) { dlg.close(); onLoadDemo?.(); return; }
      const tpl = e.target.closest('[data-io-tpl]');
      if (tpl) downloadTemplate(kind, tpl.dataset.ioTpl);
    };
    const drop = dlg.querySelector('#io-modal-drop');
    drop.ondragover = (e) => { e.preventDefault(); drop.classList.add('drag-over'); };
    drop.ondragleave = () => drop.classList.remove('drag-over');
    drop.ondrop = (e) => {
      e.preventDefault();
      e.stopPropagation();
      drop.classList.remove('drag-over');
      const files = Array.from(e.dataTransfer?.files || []);
      if (!files.length) return;
      dlg.close();
      if (onDropFiles) onDropFiles(files);
      else onPickFile?.(files[0]);
    };
    if (!dlg.open) dlg.showModal();
  }

  // ---------------------------------------------------------------- 顶栏「标注员身份」轻量入口
  function syncAnnotatorBadge() {
    const btn = document.getElementById('annotator-badge-btn');
    if (!btn) return;
    const name = getAnnotator();
    btn.textContent = name ? `👤 ${name}` : '👤 设署名';
    btn.classList.toggle('has-name', !!name);
  }

  function openAnnotatorDialog() {
    let dlg = document.getElementById('io-annotator-dialog');
    if (!dlg) {
      dlg = document.createElement('dialog');
      dlg.id = 'io-annotator-dialog';
      dlg.innerHTML = `<form id="io-annotator-form">
        <h2>标注员署名设置</h2>
        <p class="muted tiny">设置后本机全局生效：保存与导出时自动写入“标注人”字段，无需每条重复手填。</p>
        <label class="dialog-field">姓名或工号<input id="io-annotator-input" maxlength="40" placeholder="例如：张工 / A012" autocomplete="off"></label>
        <div class="dialog-actions">
          <button type="button" data-close-ann="1">取消</button>
          <button type="submit" class="primary">保存署名</button>
        </div>
      </form>`;
      document.body.append(dlg);
      dlg.addEventListener('click', (e) => { if (e.target === dlg || e.target.closest('[data-close-ann]')) dlg.close(); });
      dlg.querySelector('#io-annotator-form').addEventListener('submit', (e) => {
        e.preventDefault();
        const saved = setAnnotator(dlg.querySelector('#io-annotator-input').value);
        dlg.close();
        window.dispatchEvent(new CustomEvent('jianji:annotator-changed', { detail: { name: saved } }));
      });
    }
    dlg.querySelector('#io-annotator-input').value = getAnnotator();
    dlg.showModal();
    dlg.querySelector('#io-annotator-input').focus();
  }

  function mountTopbarControls() {
    const topbar = document.querySelector('.topbar');
    if (!topbar || document.getElementById('annotator-badge-btn')) return;
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.id = 'annotator-badge-btn';
    btn.className = 'tiny ghost annotator-chip';
    btn.title = '设置标注员姓名或工号（导出自动署名）';
    btn.addEventListener('click', openAnnotatorDialog);
    const status = document.getElementById('draft-status');
    if (status) status.before(btn);
    else topbar.append(btn);
    syncAnnotatorBadge();
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', mountTopbarControls);
  else mountTopbarControls();

  window.FramewordsIO = {
    placeTermRail,
    updateRecordStatus,
    readDraft,
    saveDraft,
    listDrafts,
    saveActiveWorkbook,
    loadActiveWorkbook,
    mediaKind,
    mediaToWorkbook,
    openLocalMedia,
    fileToWorkbookBytes,
    openImportModal,
    exportButtonsMarkup,
    downloadTemplate,
    downloadBlob,
    toCsvString,
    formatSrtTime,
    getAnnotator,
    setAnnotator,
    openAnnotatorDialog,
    isFlagged,
    toggleFlag,
    flagReason,
    readFlags,
    flagCount,
    FORMAT_SPECS,
  };
})();
