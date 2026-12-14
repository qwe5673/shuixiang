(() => {
  'use strict';
  const QC_MODE = !!window.FramewordsQC?.isQcMode();
  const liveSession = new URLSearchParams(location.search).get('live');
  const DRAFT_KEY = QC_MODE && liveSession ? 'jianji-live-draft-' + liveSession : QC_MODE ? 'framewords-t2i-draft-qc-v1' : 'framewords-t2i-draft-v1';
  let qc = null, live = null;
  const PREF_KEY = 'framewords-t2i-layout-jj1';
  const RESUME_KEY = 'framewords-t2i-resume-v1';
  const TERM_KEY = 'framewords-t2i-terms-v1';
  const TERM_USE_KEY = 'framewords-t2i-term-use-v1';
  const GUIDE_KEY = 'framewords-t2i-guide-seen';
  const GUIDE_DAY_KEY = 'framewords-t2i-guide-day';
  const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

  const LABELS = { qcResult:'质检结果', qcNote:'质检意见', qcBy:'质检员',
    id:'编号', image:'图片', type:'任务类型', prompt:'提示词', negative:'负向提示词', model:'生成模型',
    consistency:'一致性评分', mismatch:'缺失或错误元素', aesthetic:'美观度评分', regions:'缺陷区域',
    defect:'缺陷说明', caption:'反推提示词', ranking:'排序结果', best:'最佳图片', reason:'排序理由',
    tags:'问题标签', status:'标注状态', rule:'规则说明'
  };
  const TYPE_NAMES = ['图文一致性评分','画面质量评估','图像反推提示词','多图对比排序'];
  const CONTENT_ROLES = ['image', 'id', 'prompt', ...Object.keys(LABELS)
    .filter(role => !['image', 'id', 'prompt', 'type', 'status', 'rule'].includes(role))];
  const TYPE_SHORT = ['一致性','质量','反推','排序'];
  const MAIN_FIELD = ['consistency','aesthetic','caption','ranking'];
  const TEXT_FIELD = ['mismatch','defect','caption','reason'];
  const SCORE_TEXT = {
    consistency:['完全不符','大部分不符，缺少主体元素','部分一致，缺少次要元素','基本一致，细节有偏差','完全一致'],
    aesthetic:['不可用','较差，缺陷影响观感','一般，有明显瑕疵','良好，有轻微瑕疵','优秀，可直接使用']
  };
  const NUMERIC = ['consistency','aesthetic'];
  const ALIASES = { qcResult:['质检判定'], qcNote:['质检备注'], qcBy:['质检人'],
    id:['任务编号','提示词编号','id'],
    image:['图片路径','图片链接','生成图片','image','image_url'],
    type:['标注类型'],
    prompt:['正向提示词','文本提示','prompt'],
    negative:['反向提示词','negative_prompt'],
    model:['模型','model'],
    consistency:['图文一致性','一致性'],
    aesthetic:['美观度','质量评分'],
    caption:['图片描述','反推描述'],
    ranking:['排序'],
    tags:['标签','问题标签','分类标签','缺陷标签','错误类型']
  };
  const BUNDLED_BASES = ['samples/portfolio_cases/', 'samples/t2i_trial_20261128/'];
  const LETTERS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
  const MIN_CAPTION = 15;

  const $ = (selector) => document.querySelector(selector);
  const escapeHtml = (value) => String(value ?? '').replace(/[&<>"']/g, (char) => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[char]));
  const escapeXml = (value) => String(value ?? '').replace(/[&<>]/g, (char) => ({'&':'&amp;','<':'&lt;','>':'&gt;'}[char]));
  const nodes = (root, name) => Array.from(root.getElementsByTagNameNS('*', name));
  const textOf = (root, name) => nodes(root, name).map((node) => node.textContent).join('');
  const sourcePath = (base, target) => decodeURIComponent(new URL(target, `https://workbook.local/${base}`).pathname.slice(1));
  const relationsPath = (path) => path.replace(/([^/]+)$/, '_rels/$1.rels');
  const columnNumber = (column) => [...column].reduce((sum, char) => sum * 26 + char.charCodeAt(0) - 64, 0);
  const basename = (ref) => String(ref || '').replaceAll('\\','/').split('/').pop();
  const round1 = (n) => Math.round(n * 10) / 10;

  const state = {
    workbook:null, config:null, patches:{}, completed:{}, addedRows:[], deletedRows:[], groupCompleted:{},
    checkedRows:{}, row:null, filter:'全部', errors:[], urls:new Map(), folder:new Map(), folderPaths:new Map(),
    saveTimer:null, toastTimer:null, view:'import', drawer:null, focusedField:null, mode:'single', zoom:'fit',
    viewImage:null, imageInfo:{}, resolved:new Map(), showBoxes:true, showStripPanel:false, activeBox:null, restoreImportedStatus:false,
    termEdits:{}, customTags:[], mappingPreview:'', selected:new Set(), undo:[], redo:[], undoLock:false,
    listRows:[], listIndex:0, scrollRow:false, coords:'', guideShown:false
  };

  // ---------------------------------------------------------------- 工作簿解析与草稿
  function parseXml(content) {
    const doc = new DOMParser().parseFromString(content, 'application/xml');
    if (nodes(doc,'parsererror').length) throw new Error('工作簿 XML 无法解析');
    return doc;
  }

  function readRelationships(parts, path) {
    if (!parts[path]) return new Map();
    const doc = parseXml(fflate.strFromU8(parts[path]));
    return new Map(nodes(doc,'Relationship').map((node) => [node.getAttribute('Id'), { target:node.getAttribute('Target'), type:node.getAttribute('Type') }]));
  }

  function parseSheet(parts, path, sharedStrings) {
    const xml = fflate.strFromU8(parts[path]);
    const doc = parseXml(xml);
    const links = readRelationships(parts, relationsPath(path));
    const hyperlinks = new Map(nodes(doc,'hyperlink').map((node) => [node.getAttribute('ref'), links.get(node.getAttributeNS(REL_NS,'id'))?.target]));
    const cells = new Map();
    nodes(doc,'c').forEach((node) => {
      const address = node.getAttribute('r');
      const type = node.getAttribute('t');
      const raw = textOf(node,'v');
      const value = type === 's' ? sharedStrings[Number(raw)] || '' : type === 'inlineStr' ? textOf(node,'t') : raw;
      cells.set(address, { value, type, formula:nodes(node,'f').length > 0, link:hyperlinks.get(address) });
    });
    return {
      path, xml, doc, cells,
      rows:nodes(doc,'row').map((node) => Number(node.getAttribute('r'))),
      inputRows:new Set([...cells].filter(([,cell]) => cell.link || (!cell.formula && cell.type !== 'e' && String(cell.value).trim()))
        .map(([address]) => Number(address.match(/\d+/)[0]))),
      populatedRows:new Set([...cells].filter(([,cell]) => String(cell.value).trim()).map(([address]) => Number(address.match(/\d+/)[0]))),
      merges:nodes(doc,'mergeCell').map((node) => node.getAttribute('ref')),
      protected:nodes(doc,'sheetProtection').length > 0
    };
  }

  async function decodeWorkbook(bytes, fileName, base) {
    const parts = fflate.unzipSync(bytes);
    const workbookRel = [...readRelationships(parts,'_rels/.rels').values()].find((entry) => entry.type.endsWith('/officeDocument'));
    const path = workbookRel ? sourcePath('root.xml',workbookRel.target) : 'xl/workbook.xml';
    if (!parts[path]) throw new Error('不是可识别的 .xlsx 工作簿；旧版 .xls 请先另存为 .xlsx');
    const rels = readRelationships(parts,relationsPath(path));
    const stringsRel = [...rels.values()].find((entry) => entry.type.endsWith('/sharedStrings'));
    const stringsPath = stringsRel ? sourcePath(path, stringsRel.target) : null;
    const strings = stringsPath && parts[stringsPath] ? nodes(parseXml(fflate.strFromU8(parts[stringsPath])),'si').map((node) => textOf(node,'t')) : [];
    const sheets = nodes(parseXml(fflate.strFromU8(parts[path])),'sheet').map((node) => ({ name:node.getAttribute('name'), ...parseSheet(parts,sourcePath(path,rels.get(node.getAttributeNS(REL_NS,'id')).target),strings) }));
    const hash = crypto.subtle ? [...new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))].map(value => value.toString(16).padStart(2,'0')).join('') : window.sha256(bytes);
    return {
      fileName, bytes, parts, sheets, hash, base:base || '',
      media:Object.keys(parts).filter((name) => /^xl\/media\/.*\.(png|jpe?g|webp|gif|bmp|svg)$/i.test(name))
    };
  }

  function toast(message, options = {}) {
    const el = $('#toast');
    if (!el) return;
    el.textContent = message;
    el.hidden = false;
    el.classList.toggle('export-guidance', !!options.guidance);
    el.dataset.duration = String(options.duration || 5000);
    clearTimeout(state.toastTimer);
    state.toastTimer = setTimeout(() => { el.hidden = true; }, options.duration || 5000);
  }

  function readSavedDraft(hash) {
    try { return window.FramewordsIO.readDraft(DRAFT_KEY, hash); }
    catch (error) { toast(`草稿无法读取：${error.message}`); return null; }
  }

  function saveDraft() {
    if (!state.workbook) return true;
    clearTimeout(state.saveTimer);
    state.saveTimer = null;
    try {
      window.FramewordsIO.saveDraft(DRAFT_KEY, { demo:state.workbook.isSample,
        hash:state.workbook.hash, fileName:state.workbook.fileName, config:state.config,
        patches:state.patches, completed:state.completed, addedRows:state.addedRows,
        deletedRows:state.deletedRows, groupCompleted:state.groupCompleted,
        checkedRows:state.checkedRows, termEdits:state.termEdits, deletedTags:state.deletedTags, customTags:state.customTags
      });
      $('#draft-status').textContent = `已存草稿 · 改 ${Object.keys(state.patches).length}${state.addedRows.length ? ` · 增 ${state.addedRows.length}` : ''}`;
      live?.changed();
      $('#draft-status').dataset.state = 'saved'; updateRecordSaveStatus();
      return true;
    } catch (error) {
      $('#draft-status').textContent = '⚠ 本机草稿保存失败，请立即导出并保持页面打开';
      $('#draft-status').dataset.state = 'error'; updateRecordSaveStatus();
      toast(`保存失败：${error.message}`);
      return false;
    }
  }

  function scheduleSave() {
    delete $('#draft-status').dataset.state;
    $('#draft-status').textContent = '修改已记录，正在保存草稿…';
    $('#draft-status').dataset.state = 'pending';
    updateRecordSaveStatus();
    clearTimeout(state.saveTimer);
    state.saveTimer = setTimeout(saveDraft, 500);
  }

  function showView(view) {
    $('#tag-system-menu').hidden = true;
    const changed = state.view !== view;
    state.view = view;
    document.body.classList.toggle('work-mode', view === 'work');
    const action = { mapping:'import' }[view] || view;
    document.querySelectorAll('.workflow-nav button').forEach(button => {
      if (button.dataset.action === action) button.setAttribute('aria-current','page');
      else button.removeAttribute('aria-current');
    });
    document.querySelectorAll('.popup:popover-open').forEach(panel => panel.hidePopover());
    for (const name of ['import','mapping','list','work','preview']) $(`#${name}-view`).hidden = name !== view;
    $('#drawer').hidden = true;
    if (changed) window.scrollTo(0,0);
  }

  function renderImport() {
    const draft = readSavedDraft();
    $('#import-view').innerHTML = `
      <div class="import-shell">
        ${draft ? `<div class="new-draft-note"><div><strong>存在本机草稿：${escapeHtml(draft.fileName)}</strong><p class="muted">重新选择同一原文件即可自动恢复全部标注进度</p></div><button class="accent-outline tiny" data-action="choose-file">选择原文件恢复</button></div>` : ''}
        <section class="import-stage" id="drop-zone">
          <div class="import-intro">
            <span class="import-eyebrow">TEXT-TO-IMAGE ANNOTATION</span>
            <h1>文生图标注工作台</h1>
            <p>${QC_MODE ? '选择需要质检的 Excel 结果表。' : '拖入图片即可评估画面质量，也可导入任务表后绑定图片。'}</p>
            <div class="import-actions">
              <button class="primary" data-action="choose-file">选择 Excel 工作簿</button>
              ${QC_MODE ? '' : '<button class="primary" data-action="choose-media">导入图片素材</button>'}
              <button data-action="demo">打开示例数据体验</button>
            </div>
          </div>
        </section>
        <section class="import-support" aria-label="快捷入口">
          <h2>${QC_MODE ? '可拖入 Excel 结果表' : '可拖入图片或任务表'}</h2>
          <a href="samples/portfolio_cases/文生图标注示例.xlsx" download>下载示例表</a>
          <a href="samples/portfolio_cases/guide.html#images">试标指南</a>
          <a href="index.html">← 返回启动台</a>
        </section>
        <div class="import-modes" hidden aria-label="关联模块"></div>
      </div>`;
    qc?.decorateImport();
  }

  async function importTaskFile(file) {
    if (!file) return;
    try {
      const IO = window.FramewordsIO;
      const loaded = IO ? await IO.fileToWorkbookBytes('t2i', file) : { bytes: new Uint8Array(await file.arrayBuffer()), fileName: file.name };
      await loadWorkbook(loaded.bytes, loaded.fileName, '');
    } catch (error) {
      toast(`导入失败：${error.message}`);
    }
  }

  async function importDroppedFiles(files) {
    const IO = window.FramewordsIO;
    if (!files.length) return;
    if (QC_MODE || !files.some(IO.mediaKind)) {
      if (files.length === 1) await importTaskFile(files[0]);
      else toast('请一次导入一份任务表。');
      return;
    }
    try {
      const task = IO.mediaToWorkbook('t2i', files);
      await loadWorkbook(task.bytes, task.fileName, '', { media:task.media, startMedia:true });
    } catch (error) { toast(`导入失败：${error.message}`); }
  }

  async function loadWorkbook(bytes, fileName, base = '', opts = {}) {
    const isSample = !!opts.publishedResults || !!base && fileName === window.T2I_SAMPLE?.fileName;
    if (state.workbook && !opts.silent && !state.workbook.isSample && !confirm('打开其他工作簿？当前标注会保存在本机草稿中。')) return;
    if (state.workbook && (state.saveTimer || $('#draft-status').dataset.state === 'error') && !saveDraft()) return;
    delete $('#draft-status').dataset.state;
    $('#draft-status').textContent = '正在读取工作簿…';
    try {
      const workbook = await decodeWorkbook(bytes, fileName, base);
      const media = opts.media || [];
      workbook.localMedia = new Map(media.map(({ref, file}) => [ref, file]));
      if (state.saveTimer && !saveDraft()) return;
      if (opts.expectedHash && workbook.hash !== opts.expectedHash) {
        showView('import'); renderImport();
        toast('缓存的工作簿与草稿不匹配，请选择原文件恢复。');
        return;
      }
      workbook.isSample = isSample;
      for (const [key, url] of state.urls) { if (!key.startsWith('local:')) URL.revokeObjectURL(url); }
      for (const key of [...state.urls.keys()]) { if (!key.startsWith('local:')) state.urls.delete(key); }
      state.imageInfo = {}; state.resolved.clear(); state.termEdits = {}; state.deletedTags = []; state.customTags = []; state.mappingPreview = '';
      state.workbook = workbook; state.patches = {}; state.completed = {}; state.addedRows = []; state.deletedRows = [];
      state.groupCompleted = {}; state.checkedRows = {}; state.filter = '全部'; state.selected.clear();
      state.undo = []; state.redo = []; state.row = null; state.restoreImportedStatus = true;
      state.config = {
        sheet:workbook.sheets[0].name, header:1, defaultType:TYPE_NAMES[0], fields:{},
        rules:workbook.sheets.find((sheet) => /规则/.test(sheet.name))?.name || '',
        tags:workbook.sheets.find((sheet) => /标签/.test(sheet.name))?.name || '',
        index:workbook.sheets.find((sheet) => /索引|词条/.test(sheet.name))?.name || ''
      };
      const draft = readSavedDraft(workbook.hash);
      if (draft?.hash === workbook.hash) {
        state.restoreImportedStatus = false;
        state.config = draft.config; state.patches = draft.patches; state.completed = draft.completed;
        state.addedRows = draft.addedRows || []; state.deletedRows = draft.deletedRows || [];
        state.groupCompleted = draft.groupCompleted || {}; state.checkedRows = draft.checkedRows || {};
        state.termEdits = draft.termEdits || {}; state.deletedTags = draft.deletedTags || []; state.customTags = draft.customTags || [];
        if (!opts.silent) toast('已匹配同一原文件并恢复草稿。');
      } else autoMapFields();
      const rows = taskRows();
      const canAnnotate = Boolean(state.config.fields.image) && rows.some(row => imageList(row).length > 0);
      if (!canAnnotate && opts.fromCache && !opts.expectedHash && !QC_MODE) {
        await loadDemo({ silent:true, restoreWork:true, publishedResults:true });
        toast('上次的工作表没有可标注的图片，已打开内置示例。');
        return;
      }
      if (!isSample && !QC_MODE && !opts.fromCache && rows.length) {
        window.FramewordsIO.saveActiveWorkbook('t2i', bytes, fileName, workbook.hash, media).then(saved => {
          if (!saved && media.length && state.workbook === workbook) toast('图片已载入，但本机空间不足或无法缓存。请保留页面并及时导出。');
        });
      }
      $('#list-nav').disabled = !canAnnotate; $('#export-nav').disabled = !canAnnotate;
      if ($('#work-nav')) $('#work-nav').disabled = !canAnnotate;
      $('#draft-status').textContent = isSample && !opts.publishedResults ? '示例体验中 · 点顶栏「导入」载入正式文件' : `已载入 ${fileName}`;
      if (opts.startMedia && rows.length) {
        confirmMapping(true);
        return;
      }
      if (opts.restoreWork && !QC_MODE && canAnnotate) {
        if (state.restoreImportedStatus) {
          for (const row of rows) if (valueOf('status', row) === '已标注' && validateRow(row).length === 0) state.completed[rowKey(row)] = true;
          state.restoreImportedStatus = false;
        }
        saveDraft();
        const resume = opts.expectedHash && readResume();
        const row = resume?.row || rows.find(item => !state.completed[rowKey(item)]) || rows[0];
        if (opts.expectedHash) openRow(row,{saved:true});
        else showList();
        return;
      }
      if (!QC_MODE && !location.hash && canAnnotate && mappingDiagnostics(rows).issues.size === 0) {
        confirmMapping(false);
        if (!opts.silent) toast('字段已自动匹配，已进入任务清单（点「导入 → 调整列映射」可核对列）');
      } else {
        showView('mapping'); renderMapping();
      }
    } catch (error) {
      toast(`无法导入：${error.message}`);
      $('#draft-status').textContent = '导入失败，请检查文件格式';
    }
  }

  function loadDemo(opts = {}) {
    const sample = opts.publishedResults ? window.JianjiCompletedCases.t2i : window.T2I_SAMPLE;
    if (!sample) { toast('示例数据未加载，请确认 prototype/t2i_sample.js 存在。'); return Promise.resolve(); }
    return loadWorkbook(Uint8Array.from(atob(sample.data), (char) => char.charCodeAt(0)), sample.fileName, sample.base, opts);
  }

  // ---------------------------------------------------------------- 行、字段与提示词分组
  const dataSheet = () => state.workbook.sheets.find((sheet) => sheet.name === state.config.sheet);
  const patchKey = (sheet, address) => `${sheet.path}!${address}`;
  const cellValue = (sheet, address) => state.patches[patchKey(sheet,address)]?.value ?? state.addedRows.find(record => record.path === sheet.path && record.row === Number(address.match(/\d+/)[0]))?.cells[address.match(/[A-Z]+/)[0]]?.value ?? sheet.cells.get(address)?.value ?? '';
  const fieldAddress = (role, row = state.row) => state.config.fields[role] ? `${state.config.fields[role]}${row}` : '';
  const valueOf = (role, row = state.row) => fieldAddress(role, row) ? cellValue(dataSheet(), fieldAddress(role, row)) : '';
  const typeOf = (row) => TYPE_NAMES.includes(valueOf('type', row)) ? valueOf('type', row) : state.config.defaultType;
  const typeIndex = (row = state.row) => Math.max(0, TYPE_NAMES.indexOf(typeOf(row)));
  function originalRows() {
    const sheet = dataSheet();
    const hasFields = CONTENT_ROLES.some(role => state.config.fields[role]);
    return sheet.rows.filter(row => {
      if (row <= state.config.header) return false;
      if (!hasFields) return sheet.inputRows.has(row);
      return CONTENT_ROLES.some(role => {
        const address = fieldAddress(role,row);
        if (!address) return false;
        const cell = sheet.cells.get(address);
        if (role === 'image' && cell?.link) return true;
        const patch = state.patches[patchKey(sheet,address)];
        if (patch) return String(patch.value ?? '').trim() !== '';
        if (!cell || cell.type === 'e' || !String(cell.value ?? '').trim()) return false;
        if (!cell.formula) return true;
        // An image formula can contain a usable reference. Cached zeros and errors are not tasks.
        return role === 'image' && /^(?:https?:|file:|data:image\/)|\.(?:jpe?g|png|gif|webp|bmp|svg|avif|ico|apng)(?:$|[?#;；|])/i.test(cell.value);
      });
    });
  }
  const taskRows = () => [...originalRows().filter(row => !state.deletedRows.some(record => record.path === dataSheet().path && record.row === row)), ...state.addedRows.filter(record => record.path === dataSheet().path).map(record => record.row)];
  const rowKey = (row = state.row) => `${dataSheet().path}!${row}`;
  const addedRecord = (row = state.row) => state.addedRows.find(record => record.path === dataSheet().path && record.row === row);
  const groupKey = (row = state.row) => `${dataSheet().path}|${valueOf('id',row) ? `id:${valueOf('id',row)}` : valueOf('prompt',row) ? `prompt:${valueOf('prompt',row)}` : addedRecord(row)?.groupIdentity || `row:${row}`}`;
  const groupRows = (row = state.row) => taskRows().filter(candidate => groupKey(candidate) === groupKey(row)).sort((a,b) => a - b);
  const groupTasks = () => {
    const groups = new Map();
    for (const row of taskRows()) if (!groups.has(groupKey(row))) groups.set(groupKey(row), row);
    return [...groups.values()];
  };
  const navGroups = () => groupTasks().filter(row => !qc || !qc.hasBatch() || groupRows(row).some(qc.isSampled));

  function imageList(row = state.row) {
    const address = fieldAddress('image', row);
    if (!address) return [];
    const link = dataSheet().cells.get(address)?.link;
    const raw = String(cellValue(dataSheet(), address) || '');
    const list = raw.split(/[;；|\n]+/).map(item => item.trim()).filter(Boolean);
    return link && list.length <= 1 ? [link] : list;
  }

  function groupImages(row = state.row) {
    const images = [];
    for (const candidate of groupRows(row)) for (const ref of imageList(candidate)) if (!images.includes(ref)) images.push(ref);
    return images.sort((a,b) => basename(a).localeCompare(basename(b), 'zh-CN', {numeric:true}) || a.localeCompare(b));
  }

  const letterOf = (ref, row = state.row) => { const index = groupImages(row).indexOf(ref); return index < 0 ? '?' : LETTERS[index] || `#${index+1}`; };
  const refOfLetter = (letter, row = state.row) => letter && letter.length === 1 ? groupImages(row)[LETTERS.indexOf(letter)] : undefined;
  const rankingOrder = (row = state.row) => String(valueOf('ranking', row)).toUpperCase().split(/[>＞,，\s]+/).map(item => item.trim()).filter(Boolean);
  const bestName = (row = state.row) => { const ref = refOfLetter(rankingOrder(row)[0] || '', row); return ref ? basename(ref) : ''; };

  function parseRegions(value) {
    return String(value || '').split(/[;；\n]+/).map(part => part.match(/-?\d+(?:\.\d+)?/g)).filter(match => match && match.length >= 4).map(match => match.slice(0,4).map(Number));
  }
  const formatRegions = (boxes) => boxes.map(box => box.map(round1).join(',')).join('; ');

  function headerColumns() {
    return [...dataSheet().cells].filter(([address]) => Number(address.match(/\d+/)[0]) === state.config.header).map(([address,cell]) => ({ column:address.match(/[A-Z]+/)[0], label:cell.value })).sort((a,b) => columnNumber(a.column) - columnNumber(b.column));
  }

  function autoMapFields() {
    const columns = headerColumns();
    state.config.fields = Object.fromEntries(Object.entries(LABELS).map(([role,label]) => [role, columns.find((column) => [label, ...(ALIASES[role] || [])].some((name) => String(name).toLowerCase() === String(column.label).trim().toLowerCase()))?.column || '']));
  }

  // ---------------------------------------------------------------- 工作簿预检（列地图 + 预览 + 下拉验证）
  function mappingDiagnostics(rows) {
    const rolesAtColumn = new Map();
    const usedTypes = new Set(rows.map(row => typeOf(row)));
    const important = new Set(['image']);
    if (usedTypes.has(TYPE_NAMES[0])) { important.add('consistency'); important.add('mismatch'); }
    if (usedTypes.has(TYPE_NAMES[1])) { important.add('aesthetic'); important.add('defect'); }
    if (usedTypes.has(TYPE_NAMES[2])) important.add('caption');
    if (usedTypes.has(TYPE_NAMES[3])) { important.add('ranking'); important.add('reason'); }
    Object.keys(LABELS).forEach(role => {
      const column = state.config.fields[role];
      if (column) rolesAtColumn.set(column, [...(rolesAtColumn.get(column) || []), role]);
    });
    const issues = new Map();
    for (const [role,label] of Object.entries(LABELS)) {
      const column = state.config.fields[role];
      const peers = rolesAtColumn.get(column) || [];
      if (peers.length > 1) issues.set(role, `${column} 列同时分配给 ${peers.filter(item => item !== role).map(item => LABELS[item]).join('、')}`);
      else if (!column && important.has(role)) issues.set(role, `${label}尚未匹配`);
    }
    return { rolesAtColumn, issues, required:[...important] };
  }

  function renderMapping(focusSelector) {
    const sheets = state.workbook.sheets.map(sheet => sheet.name);
    const sheetOptions = (selected, optional = false) => `${optional ? '<option value="">不使用</option>' : ''}${sheets.map(name => `<option ${name === selected ? 'selected' : ''}>${escapeHtml(name)}</option>`).join('')}`;
    const columns = headerColumns();
    const rows = taskRows();
    const { rolesAtColumn, issues, required } = mappingDiagnostics(rows);
    const fields = Object.entries(LABELS);
    const mappedRequired = required.filter(role => state.config.fields[role]).length;

    const cards = columns.map(column => {
      const hits = rolesAtColumn.get(column.column) || [];
      const status = hits.length > 1 ? 'conflict' : hits.length ? 'mapped' : 'unused';
      const raw = rows.slice(0,50).map(row => String(cellValue(dataSheet(), `${column.column}${row}`) || '').trim());
      const distinct = [...new Set(raw.filter(Boolean))];
      const sample = distinct.slice(0,3).join(' / ');
      const filled = raw.filter(Boolean).length;
      const more = distinct.length > 3 ? ` 等 ${distinct.length} 种` : '';
      const isRequired = hits.some(role => required.includes(role));
      return `<article class="col-card" data-status="${status}">
        <header><b>${column.column}</b><span>${escapeHtml(column.label || '空表头')}</span>${isRequired ? '<em>必填</em>' : ''}</header>
        <p class="col-sample" title="本列共 ${filled} 行有内容，${distinct.length} 种不同取值"><i>样例</i>${sample ? escapeHtml(sample + more) : '空'}</p>
        <select data-map-column="${column.column}" aria-label="${column.column} 列映射到字段">
          <option value="">不映射</option>
          ${fields.map(([role,label]) => `<option value="${role}" ${state.config.fields[role] === column.column ? 'selected' : ''}>${label}</option>`).join('')}
        </select>
      </article>`;
    }).join('');

    const checklist = required.map(role => {
      const column = state.config.fields[role];
      return `<li data-ok="${!!column}"><span>${LABELS[role]}</span><b>${column ? escapeHtml(column) : '未映射'}</b></li>`;
    }).join('');

    const previewRoles = ['id','image','type','prompt','model','consistency','mismatch','aesthetic','regions','defect','caption','ranking','best','reason','tags'].filter(role => state.config.fields[role]);
    const previewRows = rows.slice(0,5);
    const activePreview = state.mappingPreview && state.workbook.sheets.some(s => s.name === state.mappingPreview) ? state.mappingPreview : '';
    let preview = '';
    if (activePreview) {
      const targetSheet = state.workbook.sheets.find(s => s.name === activePreview);
      const colNames = [...new Set([...targetSheet.cells.keys()].map(addr => addr.match(/[A-Z]+/)[0]))].sort((a,b) => columnNumber(a) - columnNumber(b));
      preview = targetSheet.rows.length ? `<table class="preview-table"><thead><tr><th scope="col">行</th>${colNames.map(c => `<th scope="col">${c}</th>`).join('')}</tr></thead><tbody>${targetSheet.rows.slice(0,30).map(r => `<tr><th scope="row">${r}</th>${colNames.map(c => { const val = escapeHtml(cellValue(targetSheet, `${c}${r}`)); return `<td title="${val}">${val || '<i>—</i>'}</td>`; }).join('')}</tr>`).join('')}</tbody></table>` : '<p class="mapping-message">该工作表为空。</p>';
    } else {
      preview = previewRoles.length && previewRows.length
        ? `<table class="preview-table"><thead><tr><th scope="col">行</th>${previewRoles.map(role => `<th scope="col">${LABELS[role]}</th>`).join('')}</tr></thead><tbody>${previewRows.map(row => `<tr><th scope="row">${row}</th>${previewRoles.map(role => `<td title="${escapeHtml(valueOf(role,row))}">${escapeHtml(valueOf(role,row)) || '<i>—</i>'}</td>`).join('')}</tr>`).join('')}</tbody></table>`
        : '<p class="mapping-message">还没有映射任何字段。</p>';
    }

    $('#mapping-view').innerHTML = `
      <header class="preflight-header">
        <div>
          <h1>工作簿预检</h1>
          <p class="muted">${escapeHtml(state.workbook.fileName)} · ${escapeHtml(state.config.sheet)} · ${rows.length} 条任务（${groupTasks().length} 组提示词）× ${columns.length} 列 · <b>${mappedRequired}/${required.length}</b> 必填已映射</p>
        </div>
        <div class="preflight-actions">${QC_MODE ? '<button class="primary" data-action="confirm-mapping">确认映射，设置抽检 →</button>' : `<label class="preflight-skip" title="勾选后，下次导入列结构匹配无误的表格时将直接进入标注页"><input type="checkbox" id="auto-skip-preflight" ${(() => { try { return localStorage.getItem('jianji-auto-skip-preflight') === '1' ? 'checked' : ''; } catch { return ''; } })()}>匹配无误时直达标注</label><button data-action="confirm-mapping">打开清单</button><button class="primary" data-action="confirm-start">进入标注 <kbd>↵</kbd></button>`}</div>
      </header>

      <div class="preflight-bar">
        <label>工作表<select id="sheet-select">${sheetOptions(state.config.sheet)}</select></label>
        <label>表头行<input id="header-row" type="number" min="1" step="1" value="${state.config.header}"></label>
        <label>无类型时按<select id="default-type">${TYPE_NAMES.map(type => `<option ${state.config.defaultType === type ? 'selected' : ''}>${type}</option>`).join('')}</select></label>
        <span class="bar-spacer"></span>
        <span class="bar-stat"><b>${columns.length}</b> 列</span>
        <span class="bar-stat"><b>${columns.length - [...rolesAtColumn.keys()].length}</b> 未用</span>
        <span class="bar-stat warn"><b>${issues.size}</b> 待核对</span>
      </div>

      <div class="preflight-body">
        <div class="preflight-main">
          <section class="col-map" aria-label="列映射">
            <header class="section-head"><h2>列地图</h2><span class="muted">每列一张卡：表头 · 前3种取值样例 · 映射字段（选已有字段会自动转移）</span></header>
            ${columns.length ? `<div class="col-grid">${cards}</div>` : '<p class="mapping-message warning">这一行没有读到表头，请切换工作表或调整表头行。</p>'}
            ${rows.length && rows.some(row => imageList(row).length) ? '' : `<p class="mapping-message warning">${rows.length ? '没有读到图片，请映射包含图片路径或链接的列。' : '这张表没有可标注的数据。请检查工作表、表头行或导入图片。'} ${QC_MODE ? '' : '<button type="button" class="tiny" data-action="demo">打开内置示例</button>'}</p>`}
          </section>

          <section class="data-preview">
            <header class="section-head">
              <h2>${activePreview ? `工作表预览 · ${escapeHtml(activePreview)}` : '业务预览'}</h2>
              <span class="muted">${activePreview ? '原表前 30 行只读预览' : `前 ${previewRows.length} 条 · 已映射字段`}</span>
            </header>
            <div class="sheet-tabs" role="tablist" aria-label="切换预览工作表">
              <button type="button" role="tab" aria-selected="${!activePreview}" data-preview-sheet="">映射业务预览</button>
              ${sheets.map(name => `<button type="button" role="tab" aria-selected="${activePreview === name}" data-preview-sheet="${escapeHtml(name)}">${escapeHtml(name)}</button>`).join('')}
            </div>
            <div class="preview-scroll">${preview}</div>
          </section>
        </div>

        <aside class="preflight-side">
          <section class="side-card">
            <header><h2>必填检查</h2><span>${mappedRequired}/${required.length}</span></header>
            <ul class="check-list">${checklist}</ul>
            <button class="tiny" data-action="auto-map">重新自动匹配</button>
          </section>
          <section class="side-card">
            <header><h2>辅助来源</h2></header>
            ${[['rules','规则详情表'],['tags','标签体系表'],['index','词条索引表']].map(([key,label]) => `<label>${label}<span class="aux-row"><select data-sheet-role="${key}">${sheetOptions(state.config[key],true)}</select><button type="button" class="tiny ghost" data-preview-source="${key}" ${state.config[key] ? '' : 'disabled'}>查看</button></span></label>`).join('')}
            <p class="side-note">同编号（无编号按同提示词）归为一组提示词任务；同一提示词的图片按文件名自然顺序编为 A、B、C。</p>
          </section>
          ${dropdownSummaryMarkup()}
          <section class="side-card">
            <header><h2>工作簿体检</h2></header>
            <ul class="facts">
              <li><span>工作表</span><b>${state.workbook.sheets.length}</b></li>
              <li><span>内嵌图片</span><b>${state.workbook.media.length}</b></li>
              <li><span>合并区域</span><b>${dataSheet().merges.length}</b></li>
              <li><span>工作表保护</span><b>${dataSheet().protected ? '是' : '否'}</b></li>
            </ul>
          </section>
        </aside>
      </div>`;

    if (focusSelector) ($(focusSelector) || $('[data-map-column]'))?.focus({preventScroll:true});
  }

  function confirmMapping(start = false) {
    const rows = taskRows();
    const { rolesAtColumn } = mappingDiagnostics(rows);
    if ([...rolesAtColumn.values()].some(roles => roles.length > 1)) {
      window.FramewordsIssues.show({
        title:'请核对重复映射的列',
        items:[...rolesAtColumn].filter(([,roles]) => roles.length > 1).map(([column,roles]) => ({
          title:column+' 列', detail:roles.map(role => LABELS[role]).join('、'),
          locate:() => { state.mappingPreview = ''; renderMapping(); window.FramewordsIssues.flash(document.querySelector('[data-map-column="'+column+'"]')); }
        }))
      });
      return;
    }
    if (!state.config.fields.image) {
      toast('请先映射图片列，工作台需要知道每条标注对应哪张图。');
      return;
    }
    if (!rows.some(row => imageList(row).length > 0)) {
      $('#header-row')?.focus();
      toast('表头之后没有可标注的图片，请核对工作表和图片列。');
      return;
    }
    $('#list-nav').disabled = false;
    $('#export-nav').disabled = false;
    $('#work-nav').disabled = false;
    if (state.restoreImportedStatus) {
      for (const row of rows) {
        if (valueOf('status', row) === '已标注' && validateRow(row).length === 0) state.completed[rowKey(row)] = true;
      }
      state.restoreImportedStatus = false;
    }
    if (!saveDraft()) return;
    if (qc) { qc.afterMapping(); return; }
    if (start) openRow(pendingQueue.first(rows), {saved:true});
    else showList();
  }

  // ---------------------------------------------------------------- 任务清单
  function showList() {
    if (!state.workbook) return;
    if (qc) { qc.showList(); return; }
    showView('list');
    renderList();
  }

  function rowImagesLabel(row) {
    const list = imageList(row);
    if (!list.length) return '无图';
    return list.map(ref => `${letterOf(ref, row)} (${basename(ref)})`).join('、');
  }

  function rowExcerpt(row) {
    const t = typeIndex(row);
    if (t === 0) return valueOf('consistency', row) ? `${valueOf('consistency', row)}分${valueOf('mismatch', row) ? ' · ' + valueOf('mismatch', row) : ''}` : '';
    if (t === 1) return valueOf('aesthetic', row) ? `${valueOf('aesthetic', row)}分${valueOf('defect', row) ? ' · ' + valueOf('defect', row) : ''}` : '';
    if (t === 2) return valueOf('caption', row);
    return valueOf('ranking', row) ? `${valueOf('ranking', row)}${valueOf('reason', row) ? ' · ' + valueOf('reason', row) : ''}` : '';
  }

  function renderList() {
    const groups = new Map();
    const sheetPath = dataSheet().path;
    const edited = new Set(Object.values(state.patches)
      .filter(patch => patch.path === sheetPath && patch.role !== 'status')
      .map(patch => Number(patch.address.match(/\d+$/)[0])));
    const counts = { '待标':0, '存疑':0, '已保存':0, '待修复':0 };

    for (const row of taskRows()) {
      const key = groupKey(row);
      if (!groups.has(key)) {
        const prompt = valueOf('prompt', row);
        groups.set(key, {
          key, id:valueOf('id', row), prompt:prompt || state.workbook.localMedia?.get(imageList(row)[0])?.name || '（未填写提示词）',
          negative:valueOf('negative', row), model:valueOf('model', row),
          images:groupImages(row), rows:[], saved:0, done:!!state.groupCompleted[key]
        });
      }
      const group = groups.get(key);
      const saved = !!state.completed[rowKey(row)];
      const flagged = !!window.FramewordsIO?.isFlagged(state.workbook?.hash, rowKey(row));
      const rejected = !saved && valueOf('status', row) === '质检驳回';
      const needsCheck = saved || state.checkedRows[rowKey(row)] || edited.has(row) || valueOf('status', row) === '已标注';
      const issue = needsCheck ? validateRow(row)[0] : rejected ? { message:'质检驳回，请按质检意见修正后保存' } : null;
      const status = flagged ? '存疑' : (rejected || issue) ? '待修复' : saved ? '已保存' : '待标';
      if (status === '已保存') group.saved++;
      group.rows.push({ row, status, issue, rejected, flagged });
      counts[status]++;
    }

    const total = counts['待标'] + counts['存疑'] + counts['已保存'] + counts['待修复'];
    const pct = total ? Math.round((counts['已保存'] / total) * 100) : 0;
    const visibleGroups = [];
    for (const group of groups.values()) {
      const matching = group.rows.filter(item => state.filter === '全部' || item.status === state.filter);
      if (matching.length) visibleGroups.push({ ...group, matching });
    }
    const statusTag = (status, rejected = false) => rejected ? '<span class="status-tag rejected">质检驳回</span>' : status === '存疑' ? '<span class="status-tag flagged">⚑ 存疑</span>' : `<span class="status-tag ${status === '已保存' ? 'done' : status === '待修复' ? 'issue' : ''}">${status}</span>`;
    const typeTone = (row) => ['consistency', 'quality', 'caption', 'ranking'][typeIndex(row)] || 'consistency';
    const resumePoint = readResume();
    const selectedCount = state.selected.size;
    const isCompact = state.queueMode === 'table';

    const records = visibleGroups.map(group => {
      const next = group.matching.find(item => item.status !== '已保存') || group.matching[0];
      const firstAnchorRow = group.rows[0]?.row || next.row;
      const allBlind = group.rows.every(item => typeIndex(item.row) === 2) && !QC_MODE;
      const rankRow = group.rows.find(item => typeIndex(item.row) === 3 && valueOf('ranking', item.row))?.row;
      const topLetter = rankRow ? rankingOrder(rankRow)[0] : '';
      const groupPct = group.rows.length ? Math.round((group.saved / group.rows.length) * 100) : 0;

      if (isCompact) {
        return `
        <section class="task-group">
          <header class="task-group-heading">
            <div>
              <h2 title="${escapeHtml(allBlind ? '盲标反推任务组' : group.prompt)}">${escapeHtml(allBlind ? '盲标反推任务（标注时隐藏原提示词）' : (group.prompt.length > 64 ? group.prompt.slice(0,64) + '…' : group.prompt))}</h2>
              <p>${group.id ? escapeHtml(group.id) + ' · ' : ''}${group.images.length} 张图 · ${group.saved} / ${group.rows.length} 条已保存</p>
            </div>
            <button class="primary tiny" data-row="${next.row}" ${next.issue && !next.rejected ? 'data-review-issue' : ''}>进入标注 →</button>
          </header>
          <div class="task-table-wrap">
            <table class="task-table annotation-table">
              <thead><tr><th scope="col" class="pick"></th><th scope="col">行号</th><th scope="col">标注任务</th><th scope="col">关联图</th><th scope="col">状态</th><th scope="col">操作</th></tr></thead>
              <tbody>${group.matching.map(({row,status,issue,rejected}) => {
                const excerpt = rowExcerpt(row);
                return `<tr class="task-row" data-row="${row}">
                  <td class="pick"><input type="checkbox" data-pick="${row}" ${state.selected.has(row) ? 'checked' : ''} aria-label="选择第 ${row} 行"></td>
                  <td class="mono">#${row}${addedRecord(row) ? ' · 新' : ''}</td>
                  <td><span class="task-type-pill" data-tone="${typeTone(row)}">${escapeHtml(typeOf(row))}</span>${excerpt ? `<small>${escapeHtml(excerpt)}</small>` : ''}</td>
                  <td class="mono">${escapeHtml(imageList(row).map(ref => `图 ${letterOf(ref, row)}`).join(' · ') || '—')}</td>
                  <td>${statusTag(status, rejected)}${issue ? `<div class="muted tiny">${escapeHtml(issue.message)}</div>` : ''}</td>
                  <td><button class="tiny" data-row="${row}" ${issue && !rejected ? 'data-review-issue' : ''}>标注 →</button></td>
                </tr>`;
              }).join('')}</tbody>
            </table>
          </div>
        </section>`;
      }

      const galleryHtml = group.images.length ? group.images.map(ref => {
        const letter = letterOf(ref, firstAnchorRow);
        const targetItem = group.matching.find(item => imageList(item.row).includes(ref)) || next;
        const scoreRow = group.rows.find(item => typeIndex(item.row) === 0 && imageList(item.row)[0] === ref && valueOf('consistency', item.row))?.row;
        const scoreVal = scoreRow ? `${valueOf('consistency', scoreRow)}分` : '';
        const isBest = topLetter && letter === topLetter;
        return `<button type="button" class="t2i-thumb-card" data-row="${targetItem.row}" data-open-image="${escapeHtml(ref)}" data-image-holder title="点击直接标注图 ${escapeHtml(letter)}（${escapeHtml(basename(ref))}）">
          <div class="t2i-thumb-media">
            <img data-src-ref="${escapeHtml(ref)}" alt="图 ${escapeHtml(letter)}">
            <span class="t2i-thumb-fallback">待绑定图片<small>${escapeHtml(basename(ref))}</small></span>
            <span class="t2i-thumb-letter">图 ${escapeHtml(letter)}</span>
            ${isBest ? '<span class="t2i-thumb-badge best">★ 首选</span>' : scoreVal ? `<span class="t2i-thumb-badge">${escapeHtml(scoreVal)}</span>` : ''}
          </div>
          <span class="t2i-thumb-caption">${escapeHtml(basename(ref))}</span>
        </button>`;
      }).join('') : `<div class="t2i-thumb-empty">未映射图片列</div>`;

      return `
      <section class="task-group t2i-showcase-card">
        <div class="t2i-showcase-top">
          <div class="t2i-card-gallery ${group.images.length === 1 ? 'single' : ''}" aria-label="本组生成图片预览">
            ${galleryHtml}
          </div>
          <div class="t2i-card-info">
            <div class="t2i-card-meta">
              ${group.id ? `<span class="meta-pill id">${escapeHtml(group.id)}</span>` : ''}
              <span class="meta-pill">${group.images.length} 张生成图</span>
              ${group.model ? `<span class="meta-pill">模型 · ${escapeHtml(group.model)}</span>` : ''}
              <span class="meta-pill ${group.saved === group.rows.length ? 'done' : ''}">进度 ${group.saved}/${group.rows.length}</span>
              <span class="mini-meter" aria-hidden="true"><i style="width:${groupPct}%"></i></span>
              <button class="primary tiny t2i-enter-btn" data-row="${next.row}" ${next.issue && !next.rejected ? 'data-review-issue' : ''}>${group.saved === group.rows.length ? '查看标注 →' : '开始本组标注 →'}</button>
            </div>
            <div class="t2i-card-prompt ${allBlind ? 'blind' : ''}">
              <span class="prompt-tag">${allBlind ? '盲标保护' : '文生图提示词'}</span>
              <p title="${escapeHtml(allBlind ? '' : group.prompt)}">${escapeHtml(allBlind ? '当前组为纯图像反推任务，为避免先入为主，原提示词已自动隐藏。' : group.prompt)}</p>
            </div>
            ${!allBlind && group.negative ? `<div class="t2i-card-neg"><b>负向词</b><span>${escapeHtml(group.negative)}</span></div>` : ''}
          </div>
        </div>
        <div class="t2i-subtasks" role="list" aria-label="本组标注子任务">
          ${group.matching.map(({row, status, issue, rejected}) => {
            const excerpt = rowExcerpt(row);
            const tags = splitTags(valueOf('tags', row)).slice(0, 3);
            const letters = imageList(row).map(ref => `图${letterOf(ref, row)}`).join(' · ') || '—';
            return `<div class="task-row t2i-subtask-row" role="listitem" data-row="${row}">
              <label class="pick" title="勾选批量操作"><input type="checkbox" data-pick="${row}" ${state.selected.has(row) ? 'checked' : ''} aria-label="选择第 ${row} 行"></label>
              <span class="subtask-row-no mono">#${row}${addedRecord(row) ? '+' : ''}</span>
              <span class="task-type-pill" data-tone="${typeTone(row)}">${escapeHtml(typeOf(row))}</span>
              <span class="subtask-imgs mono">${escapeHtml(letters)}</span>
              <span class="subtask-summary">${excerpt ? `<b>${escapeHtml(excerpt)}</b>` : '<em class="faint-text">待填写标注结果</em>'}${tags.map(t => `<i class="mini-tag">${escapeHtml(t)}</i>`).join('')}${issue ? `<small class="issue-inline">${escapeHtml(issue.message)}</small>` : ''}</span>
              ${statusTag(status, rejected)}
              <button class="tiny ghost subtask-go" data-row="${row}" ${issue && !rejected ? 'data-review-issue' : ''}>标注 →</button>
            </div>`;
          }).join('')}
        </div>
      </section>`;
    }).join('');

    $('#list-view').innerHTML = `
      <header class="page-title list-hero">
        <div>
          <h1>文生图任务清单</h1>
          <p class="muted">${escapeHtml(state.workbook.fileName)} · 共 <b>${groups.size}</b> 组图文 · 已完成 <b>${counts['已保存']}</b> / ${total} 条（${pct}%）</p>
        </div>
        <div class="page-title-actions">
          <button class="ghost" data-action="bind-folder" title="批量匹配本地生成图文件夹">📂 绑定图片目录</button>
          ${resumePoint ? `<button data-action="resume-last">回到上次 · #${resumePoint.row}</button>` : ''}
          <button class="mapping-button" data-action="mapping">列映射</button>
          <button class="primary" data-action="resume">${counts['已保存'] >= total && total ? '查看标注 →' : '开始标注 →'}</button>
        </div>
      </header>
      <div class="list-kpi-bar"><div class="list-kpi-fill" style="width:${pct}%"></div></div>
      <div class="task-list-top">
        <div class="task-filters" aria-label="筛选标注">${['全部','待标','存疑','已保存','待修复'].map(status => `<button data-filter="${status}" aria-pressed="${state.filter === status}">${status} <em>${status === '全部' ? total : counts[status]}</em></button>`).join('')}</div>
        <span class="list-hint"><kbd>↑</kbd><kbd>↓</kbd> 选任务 · <kbd>Enter</kbd> 进入标注</span>
        <div class="queue-views" aria-label="清单视图">
          <button data-queue-mode="showcase" aria-pressed="${!isCompact}">图文卡片</button>
          <button data-queue-mode="table" aria-pressed="${isCompact}">紧凑表格</button>
        </div>
      </div>
      ${selectedCount ? `<div class="batch-bar"><span>已勾选 <b>${selectedCount}</b> 条任务</span><button class="primary tiny" data-action="batch-complete">批量标记完成</button><button class="tiny" data-action="batch-clear">取消选择</button></div>` : ''}
      ${!visibleGroups.length ? '<p class="empty">当前筛选条件下暂无任务条目。</p>' : `<div class="task-queue">${records}</div>`}`;

    hydrateImages($('#list-view'));
    const rowEls = [...document.querySelectorAll('#list-view .task-row')];
    state.listRows = rowEls.map(element => Number(element.dataset.row));
    if (state.listIndex >= state.listRows.length) state.listIndex = Math.max(0, state.listRows.length - 1);
    paintListFocus();
  }

  function paintListFocus() {
    const rows = [...document.querySelectorAll('#list-view .task-row')];
    rows.forEach((element, index) => element.classList.toggle('focused', index === state.listIndex));
    rows[state.listIndex]?.scrollIntoView({ block:'nearest' });
  }

  function batchComplete() {
    const rows = [...state.selected].filter(row => taskRows().includes(row)).sort((a,b) => a - b);
    if (!rows.length) { toast('没有选择条目。'); return; }
    const statusColumn = state.config.fields.status;
    let done = 0, skipped = 0;
    for (const row of rows) {
      if (validateRow(row).length) { skipped += 1; continue; }
      state.completed[rowKey(row)] = true;
      if (statusColumn && !cellReadOnly(`${statusColumn}${row}`)) {
        const record = addedRecord(row);
        if (record) record.cells[statusColumn] = { value:'已标注', type:'inlineStr' };
        else {
          const address = statusColumn + row;
          const original = String(dataSheet().cells.get(address)?.value || '');
          if (original !== '已标注') state.patches[patchKey(dataSheet(), address)] = { sheet:state.config.sheet, path:dataSheet().path, address, value:'已标注', type:'inlineStr', original, role:'status' };
        }
      }
      done += 1;
    }
    state.selected.clear();
    saveDraft();
    renderList();
    toast(`批量完成 ${done} 条${skipped ? `，跳过 ${skipped} 条（有校验问题）` : ''}。`);
  }

  // ---------------------------------------------------------------- 辅助表、标签、下拉同步与词条
  function cellReadOnly(address) {
    if (!address) return true;
    if (dataSheet().protected || dataSheet().cells.get(address)?.formula) return true;
    return dataSheet().merges.some((range) => {
      const [from,to = from] = range.split(':');
      const col = columnNumber(address.match(/[A-Z]+/)[0]); const row = Number(address.match(/\d+/)[0]);
      return col >= columnNumber(from.match(/[A-Z]+/)[0]) && col <= columnNumber(to.match(/[A-Z]+/)[0]) && row >= Number(from.match(/\d+/)[0]) && row <= Number(to.match(/\d+/)[0]);
    });
  }

  function auxiliaryRows(role) {
    const sheet = state.workbook.sheets.find((entry) => entry.name === state.config[role]);
    if (!sheet) return [];
    const columns = [...sheet.cells.keys()].filter((address) => Number(address.match(/\d+/)[0]) === sheet.rows[0]).map((address) => address.match(/[A-Z]+/)[0]).sort((a,b) => columnNumber(a) - columnNumber(b));
    const rows = [...new Set([...sheet.rows, ...Object.keys(state.termEdits[sheet.path] || {}).map(Number)])].sort((a,b) => a - b);
    return rows.map((row) => columns.map((column) => ({ address:`${column}${row}`, value:state.termEdits[sheet.path]?.[row]?.[column] ?? sheet.cells.get(`${column}${row}`)?.value ?? '' })));
  }

  const xlsxContext = () => ({ sheets:state.workbook.sheets, parts:state.workbook.parts });
  const sourceDropdown = (role) => window.FramewordsXlsx?.columnDropdown(dataSheet(), state.config.fields[role], state.config.header+1, xlsxContext()) || null;
  const tagSystem = window.FramewordsTags.create({ state, $, escapeHtml, toast, auxiliaryRows, fieldAddress, cellReadOnly, valueOf, setField, taskRows, saveDraft, sourceDropdown:(role)=>sourceDropdown(role), renderEditor:()=>renderEditor(), openPanel:()=>openTagControls(), openRow:(row)=>openRow(row), rowLabel:(row)=>issueRowLabel(row), setFieldAt:(role,row,value)=>setFieldAt(role,row,value), needMapping:(title,detail)=>needMapping(title,detail) });
  const renderTags = () => tagSystem.render();
  const tagOptions = () => tagSystem.options();
  const tagSeparator = () => tagSystem.separator();
  const renderCustomTags = () => tagSystem.renderSummary();
  // 回写预览看板与映射页的标签体系卡片见 export_board.js（两个工作台共用）。
  const board = window.FramewordsBoard.create({ state, escapeHtml, labels:LABELS, tagSystem, termChanges:() => termChanges(), dropdownSummary:() => dropdownSummaryMarkup(), rerenderMapping:() => renderMapping(), backLabel:'返回提示词任务', foot:'评分写为数字，缺陷区域写为百分比坐标，排序写为 B&gt;A&gt;C 形式（字母按同一提示词图片的文件名顺序编号），最佳图片写入文件名。每条新增标注追加一行，重复提示词编号、提示词与模型，只写映射字段，不复制其他列或公式。未保存的修改不会被默默导出。' });
  function dropdownSpecs() {
    return [['tags',tagOptions().options,true],['qcResult',['通过','修改后通过','驳回'],false],['type',TYPE_NAMES,false],['consistency',['1','2','3','4','5'],false],['aesthetic',['1','2','3','4','5'],false]]
      .filter(([role,options])=>state.config.fields[role] && options.length)
      .map(([role,options,multi])=>({ role, column:state.config.fields[role], label:LABELS[role], options, multi }));
  }

  function dropdownSummaryMarkup() {
    if (!window.FramewordsXlsx) return '';
    const items = dropdownSpecs().map(spec => {
      const source = sourceDropdown(spec.role);
      if (!source) return `<li><b>${escapeHtml(spec.label)}（${spec.column}列）</b><span>导出时生成下拉 · ${spec.options.length} 项</span></li>`;
      const customSet = new Set(spec.role === 'tags' ? tagOptions().custom : []);
      const onlySource = source.options.filter(option => !spec.options.includes(option));
      const onlyPlatform = spec.options.filter(option => !source.options.includes(option) && !customSet.has(option));
      const customNote = customSet.size ? ` · 含自定义 ${customSet.size} 项` : '';
      const diff = onlySource.length || onlyPlatform.length;
      return `<li class="${diff ? 'warn' : ''}"><b>${escapeHtml(spec.label)}（${spec.column}列）</b><span>沿用原表下拉 · ${source.options.length} 项${customNote}${diff ? ' · 选项有差异' : ''}</span></li>`;
    });
    return items.length ? `<section class="side-card"><header><h2>下拉验证</h2><span>${items.length}列</span></header><ul class="dropdown-list">${items.join('')}</ul><p class="side-note">导出时自动保留并延伸 Excel 下拉到新增行。</p></section>` : '';
  }

  function applyDropdowns(parts) {
    if (!window.FramewordsXlsx) return;
    const sheet = dataSheet();
    const lastOriginalRow = Math.max(state.config.header,...sheet.populatedRows);
    const lastRow = Math.max(lastOriginalRow,...state.addedRows.filter(record=>record.path === sheet.path).map(record=>record.row));
    const specs = dropdownSpecs().map(spec=>spec.role === 'tags' ? { ...spec, rewrite:tagSystem.dropdownRewrite(), separator:tagSeparator() } : spec);
    window.FramewordsXlsx.ensureDropdowns(parts,{ sheetPath:sheet.path, specs, firstRow:state.config.header+1, lastRow, lastOriginalRow });
  }

  // 自定义标签
  const splitTags = value => tagSystem.splitTags(value);
  function renderTagControls() {
    if ($('#tag-system-menu').hidden) return;
    $('#tag-system-content').innerHTML = '<input id="tag-search" type="search" class="tag-search" placeholder="搜索标签…" aria-label="搜索标签">' + renderTags();
    const trigger = document.querySelector('[data-action="tags"]');
    renderCustomTags();
    const selected = splitTags(valueOf('tags')).length;
    if (trigger) trigger.textContent = selected ? `选择标签 · ${selected}` : '选择标签';
  }

  function openTagControls() {
    const panel = $('#tag-system-menu');
    panel.hidden = false;
    renderTagControls();
    panel.scrollIntoView({block:'nearest'});
    $('#tag-search')?.focus({preventScroll:true});
  }

  function syncFlagButton() {
    const btn = $('#flag-btn');
    if (!btn || !state.workbook || !state.row) return;
    const on = !!window.FramewordsIO?.isFlagged(state.workbook.hash, rowKey());
    btn.classList.toggle('flagged', on);
    btn.textContent = on ? '⚑ 已存疑' : '⚑ 存疑';
  }

  const flow = window.FramewordsFlow;
  const pendingQueue = flow.queue(state, taskRows, rowKey, groupKey);
  flow.bind(QC_MODE, () => {
    if (state.view !== 'work' || !state.row) return;
    if (qc) { qc.jumpPending(); return; }
    const next = pendingQueue.next();
    if (next !== undefined) { openRow(next); return; }
    toast(pendingQueue.hasFlags() ? '没有其他待标任务，清单中还有存疑项。' : '没有其他待标任务。');
  });

  function showFlagged() {
    state.filter = '存疑';
    state.listIndex = 0;
    showList();
    toast('请复核存疑任务，确认保存后会取消该条存疑。');
  }

  function toggleRowFlag() {
    if (qc || !state.workbook || !state.row || !window.FramewordsIO) return;
    if (!saveDraft()) return;
    const flagged = window.FramewordsIO.toggleFlag(state.workbook.hash, rowKey());
    syncFlagButton();
    renderRecordStrip();
    if (flagged) {
      const next = pendingQueue.next();
      if (next === undefined) { showFlagged(); return; }
      openRow(next);
      toast('已存疑，进入下一条待标任务。');
    } else {
      toast('已取消存疑标记。');
    }
  }

  function renderTagSummary() {
    const host = $('#tag-field');
    if (!host) return;
    host.innerHTML = fieldAddress('tags') ? tagSystem.quickMarkup({ label: LABELS.tags }) : '';
    syncFlagButton();
  }

  // 词条管理（本机快捷词条 + 索引表词条回写）
  function readLocalTerms() {
    try { return JSON.parse(localStorage.getItem(TERM_KEY) || '[]').filter(item => typeof item === 'string' && item.trim()); }
    catch { return []; }
  }
  function writeLocalTerms(list) {
    try { localStorage.setItem(TERM_KEY, JSON.stringify(list.slice(0,300))); return true; }
    catch (error) { toast('词条保存失败：' + error.message); return false; }
  }
  function termUsage() {
    try { return JSON.parse(localStorage.getItem(TERM_USE_KEY) || '{}'); }
    catch { return {}; }
  }
  function bumpTerm(text) {
    const map = termUsage();
    map[text] = (map[text] || 0) + 1;
    try { localStorage.setItem(TERM_USE_KEY, JSON.stringify(map)); } catch {}
  }
  function allTerms() {
    const tableRows = state.workbook ? auxiliaryRows('index').slice(1) : [];
    const local = readLocalTerms();
    const map = new Map();
    tableRows.forEach(row => {
      const text = String(row[1]?.value || row[0]?.value || '').trim();
      const name = String(row[0]?.value || '').trim();
      const sheetRow = Number(row[0]?.address?.match(/\d+$/)?.[0] || 0);
      if (text) map.set(`table:${sheetRow}:${text}`, { text, name, sheetRow, source:'table' });
    });
    local.forEach(text => {
      if (![...map.values()].some(item => item.text === text)) map.set(`local:${text}`, { text, name:'', sheetRow:0, source:'local' });
    });
    const use = termUsage();
    return [...map.values()].sort((a,b) => (use[b.text] || 0) - (use[a.text] || 0));
  }
  function renderTermRail() {
    const host = $('#term-rail');
    if (!host) return;
    const prompt = typeIndex() === 0 && document.querySelector('#edit-mismatch:not([readonly])') ? promptTerms() : [];
    const terms = allTerms().filter(term => !prompt.includes(term.text) && !prompt.includes(term.name)).slice(0,8);
    const promptButtons = prompt.map(part => `<button class="term-chip" type="button" data-prompt-chip="${escapeHtml(part)}" title="${escapeHtml('填入缺失：' + part)}">${escapeHtml(part)}</button>`).join('');
    host.innerHTML = `<span class="rail-label">提示词条</span>${promptButtons}${terms.map(term => `<button class="term-chip" type="button" data-term="${escapeHtml(term.text)}" title="${escapeHtml(term.name ? `${term.name}：${term.text}` : term.text)}（${term.source === 'table' ? '索引表' : '本机快捷'}）">${escapeHtml((term.name || term.text).slice(0,14))}</button>`).join('')}<button class="term-chip manage" type="button" data-action="terms">＋管理</button>`;
  }
  function renderTermMenu() {
    const host = $('#term-list');
    if (!host) return;
    const use = termUsage();
    const terms = allTerms();
    host.innerHTML = terms.length ? terms.map(term => `<div class="term-row">
        <span class="term-text" title="${escapeHtml(term.text)}">${term.name && term.name !== term.text ? `<b>${escapeHtml(term.name)}</b> · ` : ''}${escapeHtml(term.text)}</span>
        ${term.source === 'table' ? '<em class="term-badge">索引表</em>' : ''}
        <span class="term-use" title="已使用次数">${use[term.text] || 0}</span>
        <button class="tiny" type="button" data-term-use="${escapeHtml(term.text)}">插入</button>
        ${term.source === 'table' && term.sheetRow ? `<button class="tiny ghost" type="button" data-sheet-term-edit="${term.sheetRow}" title="编辑并回写词条索引表">✎</button>` : ''}
        ${term.source === 'local' ? `<button class="tiny ghost" type="button" data-term-del="${escapeHtml(term.text)}" title="删除这条词条">删</button>` : ''}
      </div>`).join('') : '<p class="muted tiny">还没有词条。上面输入一句常用话术回车添加，或点右上角“＋ 写入索引表”。</p>';
  }
  function openTermMenu() {
    renderTermMenu();
    const panel = $('#term-menu');
    if (!panel) return;
    panel.showPopover();
    setTimeout(() => $('#term-input')?.focus(), 30);
  }
  function addTerm(text) {
    const value = String(text || '').trim();
    if (!value) return;
    const list = readLocalTerms();
    if (allTerms().some(term => term.text === value)) { toast('这条词条已经存在。'); return; }
    list.unshift(value);
    if (!writeLocalTerms(list)) return;
    renderTermMenu(); renderTermRail();
    toast('已添加词条：' + value.slice(0,20));
  }
  function removeTerm(text) {
    const list = readLocalTerms().filter(item => item !== text);
    if (!writeLocalTerms(list)) return;
    renderTermMenu(); renderTermRail();
  }
  function useTerm(text) {
    if (!text) return;
    insertText(text);
    bumpTerm(text);
    renderTermRail(); renderTermMenu();
  }

  function openSheetTermEditor(rowNum = 0) {
    const sheet = state.workbook?.sheets.find(item => item.name === state.config?.index);
    if (!sheet || sheet.protected) { toast('当前工作簿未指定可编辑的“词条索引”工作表，可在预检页辅助来源中设置。'); return; }
    document.querySelectorAll('.popup:popover-open').forEach(p => p.hidePopover());
    const term = rowNum ? auxiliaryRows('index').slice(1).find(r => Number(r[0]?.address?.match(/\d+$/)?.[0]) === Number(rowNum)) : null;
    if (term?.some(cell => sheet.cells.get(cell.address)?.formula)) { toast('此词条包含公式，请在 Excel 中编辑。'); return; }
    $('#term-dialog').dataset.row = rowNum ? String(rowNum) : '';
    $('#term-dialog-title').textContent = rowNum ? '编辑索引表词条' : '新增索引表词条';
    $('#term-name').value = term?.[0]?.value || '';
    $('#term-content').value = term?.[1]?.value || '';
    $('#term-dialog').showModal();
    $('#term-name').focus();
  }
  function saveSheetTermEditor() {
    const name = $('#term-name').value.trim();
    const content = $('#term-content').value.trim();
    if (!name || !content) return;
    const sheet = state.workbook?.sheets.find(item => item.name === state.config?.index);
    const header = auxiliaryRows('index')[0] || [];
    if (!sheet || header.length < 2) { toast('词条索引表需要包含名称和标准说法至少两列。'); return; }
    const edits = state.termEdits[sheet.path] ||= {};
    const row = Number($('#term-dialog').dataset.row) || Math.max(...sheet.rows, ...Object.keys(edits).map(Number)) + 1;
    const previous = edits[row];
    edits[row] = { ...previous, [header[0].address.match(/[A-Z]+/)[0]]:name, [header[1].address.match(/[A-Z]+/)[0]]:content };
    if (!saveDraft()) { if (previous) edits[row] = previous; else delete edits[row]; return; }
    $('#term-dialog').close();
    renderTermRail(); renderTermMenu();
    if (!$('#drawer').hidden && state.drawer === 'index') showDrawer('index', $('#index-search')?.value || '');
    toast('索引表词条已保存，导出 Excel 时将同步写回。');
  }

  function termChanges() {
    return Object.entries(state.termEdits || {}).flatMap(([path,rows]) => {
      const sheet = state.workbook.sheets.find(item => item.path === path);
      if (!sheet) return [];
      return Object.entries(rows).flatMap(([row,columns]) => Object.entries(columns).map(([column,value]) => {
        const original = sheet.rows.includes(Number(row)) ? sheet.cells.get(column + row)?.value ?? '' : null;
        return { sheet:sheet.name, path, sheetData:sheet, row:Number(row), column, address:column + row, value, original:original ?? '新增行', appended:original === null, label:sheet.name === state.config.tags ? '标签体系' : '词条索引' };
      })).filter(change => change.appended || String(change.value) !== String(change.original));
    });
  }

  function exportTermEdits(parts) {
    const changes = termChanges();
    for (const path of new Set(changes.map(change => change.path))) {
      const own = changes.filter(change => change.path === path); const sheet = own[0].sheetData;
      let xml = fflate.strFromU8(parts[path]);
      for (const change of own.filter(item => !item.appended)) xml = patchCellXml(xml, { address:change.address, value:change.value, type:'inlineStr' });
      const appended = [...new Set(own.filter(item => item.appended).map(item => item.row))].map(row => ({ row, styleRow:sheet.rows[1] || sheet.rows[0], cells:Object.fromEntries(own.filter(item => item.row === row).map(item => [item.column, { value:item.value, type:'inlineStr' }])) }));
      if (appended.length) xml = appendWorksheetRows(xml, appended, sheet);
      parts[path] = fflate.strToU8(xml);
      if (appended.length) extendDataRanges(parts, sheet, appended);
    }
  }

  // ---------------------------------------------------------------- 编辑区渲染
  function fieldError(role) { return state.errors.find((issue) => issue.role === role); }

  function fieldMarkup(role, options = {}) {
    const address = fieldAddress(role);
    if (!address) return options.optional ? '' : `<p class="unavailable">未映射${LABELS[role]}列，请先在工作簿预检中指定。</p>`;
    const value = valueOf(role);
    const error = fieldError(role);
    const changed = !!addedRecord() || !!state.patches[patchKey(dataSheet(), address)];
    const readonly = cellReadOnly(address);
    const attrs = `data-field="${role}" id="edit-${role}" class="${error ? 'invalid' : ''}" aria-invalid="${!!error}"${TEXT_FIELD.includes(role) ? ` aria-describedby="guide-lead-${role}"` : ''}${options.placeholder ? ` placeholder="${escapeHtml(options.placeholder)}"` : ''}`;
    const control = readonly ? `<span class="field-readonly">${escapeHtml(value)}（只读）</span>` : options.input ? `<input ${attrs} value="${escapeHtml(value)}" autocomplete="off">` : `<textarea ${attrs}>${escapeHtml(value)}</textarea>`;
    return `<div class="excel-field ${changed ? 'changed' : ''}${options.compact ? ' compact-optional' : ''}" data-editor-role="${role}">
      <div class="field-heading"><label for="edit-${role}">${LABELS[role]}</label><span class="badge-changed" ${changed ? '' : 'hidden'}>已修改</span><span class="cell-origin">${address}</span></div>
      ${control}${options.after || ''}<span class="field-error">${error ? escapeHtml(error.message) : ''}</span>
    </div>`;
  }

  function scoreMarkup(role) {
    const address = fieldAddress(role);
    if (!address) return `<p class="unavailable">未映射${LABELS[role]}列，请先在工作簿预检中指定。</p>`;
    const value = String(valueOf(role)).trim();
    const error = fieldError(role);
    const changed = !!addedRecord() || !!state.patches[patchKey(dataSheet(), address)];
    if (cellReadOnly(address)) return `<div class="excel-field"><div class="field-heading"><span>${LABELS[role]}</span><span class="cell-origin">${address}</span></div><span class="field-readonly">${escapeHtml(value)}（只读）</span></div>`;
    const text = value ? `${escapeHtml(value)} 分 · ${escapeHtml(SCORE_TEXT[role][Number(value) - 1] || '不在 1–5 分范围内')}` : '请选择分数，也可直接按数字键 1–5';
    return `<div class="excel-field score-field ${changed ? 'changed' : ''}" data-editor-role="${role}">
      <div class="field-heading"><span>${LABELS[role]}</span><span class="badge-changed" ${changed ? '' : 'hidden'}>已修改</span><span class="cell-origin">${address}</span></div>
      <div class="score-buttons ${error ? 'invalid' : ''}" data-field="${role}" tabindex="-1" role="radiogroup" aria-label="${LABELS[role]}">
        ${[1,2,3,4,5].map(n => `<button type="button" role="radio" aria-checked="${value === String(n)}" class="${value === String(n) ? 'chosen' : ''}" data-score-role="${role}" data-score="${n}" title="${n} · ${SCORE_TEXT[role][n-1]}">${n}</button>`).join('')}
      </div>
      <p class="score-text">${text}</p>
      <span class="field-error">${error ? escapeHtml(error.message) : ''}</span>
    </div>`;
  }

  function promptTerms() {
    if (String(valueOf('consistency')).trim() === '5') return [];
    const prompt = String(valueOf('prompt'));
    return [...new Set(prompt.split(/[，,。；;、\n]+/).map(part => part.trim()).filter(Boolean))];
  }

  function regionsMarkup() {
    const address = fieldAddress('regions');
    if (!address) return '<p class="unavailable">未映射缺陷区域列，框选功能不可用。</p>';
    const boxes = parseRegions(valueOf('regions'));
    const error = fieldError('regions');
    const readOnly = cellReadOnly(address);
    return `<div class="excel-field" data-editor-role="regions">
      <div class="field-heading"><span>缺陷区域</span><span class="cell-origin">${address}</span></div>
      ${readOnly ? '<span class="field-readonly">只读单元格，不能框选</span>' : '<p class="region-hint">在左侧单图上按住拖动即可框选缺陷（百分比坐标 x,y,宽,高）。点“区域N”插入说明引用。</p>'}
      ${boxes.length ? `<ol class="region-list">${boxes.map((box,index) => `<li class="${state.activeBox === index ? 'active' : ''}"><button type="button" data-region-cite="${index}">区域${index+1}</button><span class="mono">${box.map(round1).join(', ')}</span>${readOnly ? '' : `<button type="button" class="region-delete" data-region-delete="${index}" aria-label="删除区域${index+1}">×</button>`}</li>`).join('')}</ol>` : '<p class="muted region-empty">尚未框选区域（可选）。</p>'}
      <span class="field-error">${error ? escapeHtml(error.message) : ''}</span>
    </div>`;
  }

  function rankingPillsHtml() {
    const images = imageList();
    const order = rankingOrder();
    return images.map((_, index) => {
      const letter = order[index];
      return letter
        ? `<span class="rank-pill filled">${index === 0 ? '★ ' : ''}第${index+1}名 <b>${escapeHtml(letter)}</b></span>`
        : `<span class="rank-pill">第${index+1}名 待选</span>`;
    }).join('<span class="rank-arrow">›</span>');
  }

  function rankingMarkup() {
    const address = fieldAddress('ranking');
    if (!address) return '<p class="unavailable">未映射排序结果列，请先在工作簿预检中指定。</p>';
    const order = rankingOrder();
    const error = fieldError('ranking');
    const bestError = fieldError('best');
    const bestHint = fieldAddress('best')
      ? `<span class="best-inline" data-editor-role="best" title="同步回写最佳图片列 ${escapeHtml(fieldAddress('best'))}">${order[0] ? `★ 最佳：<b>${escapeHtml(valueOf('best') || bestName())}</b>` : '第1名自动写入最佳图'}</span>`
      : '';
    return `<div class="excel-field ranking-field" data-editor-role="ranking">
      <div class="field-heading"><label for="edit-ranking">排序结果</label>${bestHint}<span class="cell-origin">${address}</span></div>
      <p class="region-hint">对比图中依次点击，或按键盘 <kbd>A</kbd><kbd>B</kbd><kbd>C</kbd> / <kbd>1</kbd><kbd>2</kbd><kbd>3</kbd> 排序（<kbd>⌫</kbd> 撤回）</p>
      <div class="ranking-pills" id="ranking-pills">${rankingPillsHtml()}</div>
      <div class="ranking-input"><input data-field="ranking" id="edit-ranking" class="${error ? 'invalid' : ''}" value="${escapeHtml(valueOf('ranking'))}" placeholder="如 B>A>C" autocomplete="off" ${cellReadOnly(address) ? 'readonly' : ''}><button type="button" class="tiny" data-action="clear-ranking">清空</button></div>
      <span class="field-error">${error ? escapeHtml(error.message) : bestError ? escapeHtml(bestError.message) : ''}</span>
    </div>`;
  }

  function renderEditor() {
    const typeName = typeOf(state.row);
    const type = typeIndex();
    const images = imageList();
    const imageError = fieldError('image');
    $('#row-images-bar').innerHTML = type === 3 && !imageError ? '' : `<div class="row-images">
      <div class="row-images-head"><strong>本条标注图片</strong><span class="mono">${escapeHtml(fieldAddress('image'))}</span></div>
      <div class="row-images-list">${images.map(ref => `<button type="button" class="image-chip ${ref === state.viewImage && state.mode === 'single' ? 'viewing' : ''}" data-view-image="${escapeHtml(ref)}">${escapeHtml(letterOf(ref))} · ${escapeHtml(basename(ref))}</button>`).join('') || '<em class="muted">未填写图片</em>'}</div>
      <span class="field-error">${imageError ? escapeHtml(imageError.message) : ''}</span>
    </div>`;

    let content = '';
    if (type === 0) {
      const fullMatch = String(valueOf('consistency')).trim() === '5' && !String(valueOf('mismatch')).trim();
      content = `${scoreMarkup('consistency')}${fieldMarkup('mismatch', { compact:fullMatch, placeholder:fullMatch ? '5分完全一致无需填写缺失项（可选备注）' : '例：前景为雪地，且有一排观众' })}`;
    }
    if (type === 1) {
      const goodQuality = Number(valueOf('aesthetic')) >= 4 && !parseRegions(valueOf('regions')).length && !String(valueOf('defect')).trim();
      content = `${scoreMarkup('aesthetic')}${regionsMarkup()}${fieldMarkup('defect', { compact:goodQuality, placeholder:goodQuality ? '4–5分且无框选时可免填缺陷说明（可选备注）' : '例：区域1：狐狸出现两条尾巴' })}`;
    }
    if (type === 2) {
      const length = String(valueOf('caption')).replace(/\s/g,'').length;
      content = fieldMarkup('caption', { placeholder:'画面里有什么？它在哪里？写下能看清的细节。', after:`<p class="char-count ${length && length < MIN_CAPTION ? 'short' : ''}">已写 ${length} 字 · 不少于 ${MIN_CAPTION} 字</p>` });
    }
    if (type === 3) content = `${rankingMarkup()}${fieldMarkup('reason', { placeholder:'例：B 的喷柱清楚；A 的喷柱受右侧水汽干扰；C 的市集画面没有喷柱' })}`;

    $('#editor-title').textContent = typeName;
    $('#editor-title').dataset.type = typeName;
    const guide = TEXT_FIELD[type] ? window.FramewordsWritingGuide.markup(TEXT_FIELD[type]) : '';
    $('#editor-content').innerHTML = `<div id="record-edit-anchor">${guide}${content}<div class="term-rail" id="term-rail"></div></div>`;
    hydrateImages($('#editor-content'));

    state.coords = [...document.querySelectorAll('#editor-content [data-editor-role]')]
      .map(node => fieldAddress(node.dataset.editorRole)).filter(Boolean)
      .concat(fieldAddress('tags') ? [fieldAddress('tags')] : []).join(' ');

    renderTagControls();
    renderTagSummary();
    renderRecordActions();
    renderTermRail();
    qc?.decorateEditor();
    live?.decorateEditor();
  }

  function updateRecordSaveStatus() {
    if (state.row && !qc) window.FramewordsIO.updateRecordStatus(!!state.completed[rowKey()], !!state.errors.length);
  }

  function renderRecordActions() {
    if (qc) { qc.renderActions(); return; }
    updateRecordSaveStatus();
    const rows = groupRows();
    const savedCount = rows.filter(row => state.completed[rowKey(row)]).length;
    const progressText = $('#wb-progress-text'); const progressBar = $('#wb-progress-bar');
    if (progressText) progressText.textContent = `${savedCount} / ${rows.length} 已保存`;
    if (progressBar) progressBar.style.width = `${rows.length ? Math.round(savedCount / rows.length * 100) : 0}%`;
  }

  function renderWorkHeader() {
    const current = groupKey();
    const groups = navGroups();
    const index = groups.findIndex(row => groupKey(row) === current);
    const rows = groupRows();
    const visibleRows = rows.filter(row => !qc || !qc.hasBatch() || qc.isSampled(row) || row === state.row);
    const recordIndex = visibleRows.indexOf(state.row);

    const switchSelect = $('#group-switch');
    if (switchSelect) {
      const blind = typeIndex() === 2 && !QC_MODE;
      switchSelect.innerHTML = groups.map(row => {
        const id = valueOf('id', row);
        const image = state.workbook.localMedia?.get(imageList(row)[0])?.name || basename(imageList(row)[0]);
        const label = String((blind ? '' : valueOf('prompt',row)) || image || '图片任务').slice(0,26);
        return `<option value="${row}" ${groupKey(row) === current ? 'selected' : ''}>${escapeHtml([id, label].filter(Boolean).join(' · '))}</option>`;
      }).join('');
    }
    if ($('#prev-group')) $('#prev-group').disabled = index <= 0;
    if ($('#next-group')) $('#next-group').disabled = index >= groups.length - 1;

    const firstRow = rows[0];
    $('#prompt-id-chip').textContent = (firstRow !== undefined ? valueOf('id', firstRow) : '') || '';
    $('#image-count-chip').textContent = `${groupImages().length} 张图`;
    $('#task-heading').textContent = qc ? qc.groupProgress(rows) : `提示词 ${index+1}/${groups.length}${state.groupCompleted[current] ? ' · 已完成' : ''}`;
    $('#record-counter').innerHTML = `第 <b>${recordIndex+1}</b> / 共 ${visibleRows.length} 条`;

    renderRecordStrip();
    renderRecordActions();
  }

  function renderRecordStrip() {
    const strip = $('#record-strip');
    if (!strip) return;
    const rows = groupRows().filter(row => !qc || !qc.hasBatch() || qc.isSampled(row) || row === state.row);
    strip.innerHTML = rows.map((row,index) => {
      const saved = !!state.completed[rowKey(row)];
      const flagged = !!window.FramewordsIO?.isFlagged(state.workbook?.hash, rowKey(row));
      const rejected = !saved && valueOf('status', row) === '质检驳回';
      const checked = saved || state.checkedRows[rowKey(row)];
      const issue = checked && validateRow(row).length > 0;
      const imgs = imageList(row).map(ref => letterOf(ref, row)).join('') || '—';
      const prefix = qc ? qc.optionPrefix(row) : '';
      return `<button class="rec-chip${row === state.row ? ' on' : ''}${!qc && saved ? ' done' : ''}${!qc && flagged ? ' flagged' : ''}${!qc && rejected ? ' rejected' : ''}${issue ? ' issue' : ''}" data-row="${row}" data-type="${typeOf(row)}" title="Excel 第 ${row} 行 · ${escapeHtml(typeOf(row))}">
        <b>${prefix}${index+1}</b>${flagged ? '⚑ ' : ''}${escapeHtml(TYPE_SHORT[typeIndex(row)])}<em>${escapeHtml(imgs)}</em>
      </button>`;
    }).join('') + (qc ? '' : '<button class="rec-chip add" data-action="new-record">＋ 新增</button>');
    const current = strip.querySelector('.rec-chip.on');
    if (current && state.scrollRow) { current.scrollIntoView({ block:'nearest', inline:'nearest' }); state.scrollRow = false; }
  }

  // ---------------------------------------------------------------- 图片解析、单图/对比舞台与缩略图条
  const encodePath = (path) => path.split('/').map(part => encodeURIComponent(part)).join('/');
  const rowImages = (row = state.row) => imageList(row);

  function embeddedUrl(path) {
    if (!state.urls.has(path)) {
      const ext = path.split('.').pop().toLowerCase();
      const type = { png:'image/png', jpg:'image/jpeg', jpeg:'image/jpeg', webp:'image/webp', gif:'image/gif', bmp:'image/bmp', svg:'image/svg+xml' }[ext] || 'application/octet-stream';
      state.urls.set(path, URL.createObjectURL(new Blob([state.workbook.parts[path]], { type })));
    }
    return state.urls.get(path);
  }

  function imageCandidates(ref) {
    const out = [];
    const imported = window.FramewordsIO.openLocalMedia(state.workbook, state.urls, ref);
    if (imported) return [{url:imported, label:'导入的本地图片'}];
    const normalized = String(ref || '').trim().replaceAll('\\','/');
    if (!normalized) return out;
    const lower = normalized.toLowerCase();
    const name = basename(lower);
    for (const [path,url] of state.folderPaths) if (lower === path || lower.endsWith(`/${path}`)) { out.push({ url, label:'绑定文件夹' }); break; }
    if (state.folder.has(name)) out.push({ url:state.folder.get(name), label:'绑定图片' });
    const embedded = state.workbook.media.find(path => basename(path).toLowerCase() === name);
    if (embedded) out.push({ url:embeddedUrl(embedded), label:'工作簿内嵌图' });
    if (/^(https?:|data:|blob:)/i.test(normalized)) out.push({ url:normalized, label:'原表网络链接' });
    else if (/^[a-z]:\//i.test(normalized)) out.push({ url:`file:///${encodePath(normalized)}`, label:'原表本地路径' });
    else if (normalized.startsWith('file:')) out.push({ url:normalized, label:'原表本地路径' });
    else {
      const relative = normalized.replace(/^\.\//,'');
      for (const base of [state.workbook.base, ...BUNDLED_BASES].filter(Boolean)) out.push({ url:base + encodePath(relative), label:'配套示例图' });
      out.push({ url:encodePath(relative), label:'相对路径' });
    }
    return out.filter((item,index) => out.findIndex(other => other.url === item.url) === index);
  }

  function loadImageInto(img, ref, done) {
    const cached = state.resolved.get(ref);
    const candidates = cached && cached !== 'missing' ? [cached] : cached === 'missing' ? [] : imageCandidates(ref);
    let index = 0;
    const fail = () => {
      if (!cached || cached !== 'missing') state.resolved.set(ref, 'missing');
      img.removeAttribute('src');
      img.classList.add('missing');
      img.closest('[data-image-holder]')?.classList.add('missing');
      done?.(false);
    };
    if (!candidates.length) { fail(); return; }
    img.onerror = () => {
      index += 1;
      if (index < candidates.length) img.src = candidates[index].url;
      else { if (cached) state.resolved.delete(ref); fail(); }
    };
    img.onload = () => {
      state.resolved.set(ref, candidates[index]);
      img.classList.remove('missing');
      img.closest('[data-image-holder]')?.classList.remove('missing');
      const known = !!state.imageInfo[ref];
      state.imageInfo[ref] = { w:img.naturalWidth, h:img.naturalHeight, label:candidates[index].label };
      if (!known && ref === state.viewImage && state.view === 'work') renderFacts();
      done?.(true);
    };
    img.src = candidates[0].url;
  }

  function hydrateImages(root) {
    root.querySelectorAll('img[data-src-ref]').forEach(img => { if (img.dataset.srcRef) loadImageInto(img, img.dataset.srcRef); });
  }

  function currentViewImage() {
    const images = groupImages();
    if (!images.includes(state.viewImage)) state.viewImage = rowImages()[0] || images[0] || null;
    return state.viewImage;
  }

  function canDrawRegions() {
    return typeIndex() === 1 && fieldAddress('regions') && !cellReadOnly(fieldAddress('regions')) && state.mode === 'single' && state.viewImage === rowImages()[0];
  }

  function renderPromptCard() {
    if (typeIndex() === 2) {
      if (QC_MODE) {
        const prompt = valueOf('prompt');
        $('#prompt-card').innerHTML = `<details class="prompt-blind-qc"><summary><span>盲标反推</span>质检对照原提示词（默认折叠防干扰，点击展开）</summary><p>${escapeHtml(prompt) || '<em>未提供原提示词</em>'}</p></details>`;
      } else {
        $('#prompt-card').innerHTML = '<div class="prompt-blind"><span>盲标保护</span><p>图像反推提示词模式下已自动隐藏原提示词与负向词，请仅根据画面客观描述主体、动作、场景、光线与风格。</p></div>';
      }
      return;
    }
    const prompt = valueOf('prompt'); const negative = valueOf('negative'); const model = valueOf('model');
    $('#prompt-card').innerHTML = prompt || negative || model
      ? `<div class="prompt-main"><span>提示词</span><p>${escapeHtml(prompt) || '<em>未映射提示词列</em>'}</p></div>${negative || model ? `<div class="prompt-extra">${negative ? `<span><b>负向</b>${escapeHtml(negative)}</span>` : ''}${model ? `<span><b>模型</b>${escapeHtml(model)}</span>` : ''}</div>` : ''}`
      : '<p class="muted tiny">原表未提供提示词，可在工作簿预检中指定提示词列。</p>';
  }

  function showMediaMessage(message, withActions) {
    const warning = $('#media-warning');
    warning.replaceChildren();
    const text = document.createElement('p'); text.textContent = message;
    warning.append(text);
    if (withActions) {
      const actions = document.createElement('div'); actions.className = 'media-recovery-actions';
      for (const [action,label] of [['retry-media','重新加载'],['bind-folder','绑定图片文件夹'],['bind-files','选择多张图片']]) {
        const button = document.createElement('button'); button.dataset.action = action; button.textContent = label; actions.append(button);
      }
      warning.append(actions);
    }
    warning.hidden = false;
  }

  function fitImage() {
    const img = $('#main-image'); const stage = $('#image-stage');
    if (!img?.naturalWidth || !stage) return;
    const scale = state.zoom === 'fit' ? Math.min(4, (stage.clientWidth - 24) / img.naturalWidth, (stage.clientHeight - 24) / img.naturalHeight) : Number(state.zoom);
    img.style.width = `${Math.max(40, Math.round(img.naturalWidth * scale))}px`;
    img.style.height = `${Math.max(40, Math.round(img.naturalHeight * scale))}px`;
  }

  function applyCompareZoom() {
    const host = $('#image-view');
    const zoom = Number(state.zoom) || 1;
    const {x, y} = state.comparePan || {x:0, y:0};
    host.style.setProperty('--compare-zoom', zoom);
    host.style.setProperty('--compare-x', zoom > 1 ? `${x}%` : '0%');
    host.style.setProperty('--compare-y', zoom > 1 ? `${y}%` : '0%');
    host.classList.toggle('compare-zoomed', state.mode === 'compare' && zoom > 1);
  }

  function setupComparePan() {
    const host = $('#image-view');
    let drag;
    let moved = false;
    host.addEventListener('pointerdown', event => {
      moved = false;
      const image = event.target.closest('.compare-image');
      if (!image || !host.classList.contains('compare-zoomed') || event.button !== 0) return;
      const {x, y} = state.comparePan || {x:0, y:0};
      drag = {id:event.pointerId, left:event.clientX, top:event.clientY, width:image.clientWidth, height:image.clientHeight, x, y};
    });
    host.addEventListener('pointermove', event => {
      if (!drag || drag.id !== event.pointerId) return;
      const dx = event.clientX - drag.left;
      const dy = event.clientY - drag.top;
      if (!moved && Math.hypot(dx,dy) < 4) return;
      if (!moved) { moved = true; host.setPointerCapture(event.pointerId); }
      const limit = (Number(state.zoom) - 1) * 50;
      const clamp = value => Math.min(limit, Math.max(-limit,value));
      state.comparePan = {x:clamp(drag.x + 100 * dx / drag.width), y:clamp(drag.y + 100 * dy / drag.height)};
      applyCompareZoom();
    });
    window.addEventListener('pointerup', () => { drag = null; });
    window.addEventListener('pointercancel', () => { drag = null; moved = false; });
    host.addEventListener('click', event => {
      if (moved && event.detail) { event.stopPropagation(); moved = false; }
    }, true);
  }

  function renderRegions() {
    const layer = $('#region-layer');
    if (!layer) return;
    const show = state.showBoxes && typeIndex() === 1 && state.viewImage === rowImages()[0];
    const boxes = show ? parseRegions(valueOf('regions')) : [];
    layer.innerHTML = boxes.map((box,index) => `<div class="region-box ${state.activeBox === index ? 'active' : ''}" style="left:${box[0]}%;top:${box[1]}%;width:${box[2]}%;height:${box[3]}%" data-region-box="${index}"><span>${index+1}</span></div>`).join('');
  }

  function renderImageView() {
    const ref = currentViewImage();
    const images = state.mode === 'compare' ? (typeIndex() === 3 ? rowImages() : groupImages()) : [];
    $('#mode-single').classList.toggle('active', state.mode === 'single');
    $('#mode-compare').classList.toggle('active', state.mode === 'compare');
    $('#zoom').querySelector('[value="1"]').textContent = state.mode === 'compare' ? '1× 对比' : '100%';
    $('#zoom').querySelector('[value="2"]').textContent = state.mode === 'compare' ? '2× 对比' : '200%';
    $('#box-button').hidden = typeIndex() !== 1;
    $('#box-button').classList.toggle('active', state.showBoxes && typeIndex() === 1);
    if ($('#strip-panel')) $('#strip-panel').hidden = !state.showStripPanel;
    $('#strip-toggle-btn')?.classList.toggle('active', state.showStripPanel);
    $('#media-warning').hidden = true;
    $('#image-stage').classList.toggle('compare', state.mode === 'compare');
    $('#image-stage').classList.toggle('zoomed', state.mode === 'single' && state.zoom !== 'fit');
    applyCompareZoom();
    const all = groupImages();
    $('#image-info').textContent = ref ? `${letterOf(ref)} · ${all.indexOf(ref) + 1} / ${all.length}` : '0 / 0';
    $('#media-name').textContent = ref ? basename(ref) : '未填写图片';

    if (state.mode === 'compare') {
      const order = typeIndex() === 3 ? rankingOrder() : [];
      const columns = images.length <= 3 ? Math.max(1, images.length) : Math.ceil(Math.sqrt(images.length));
      $('#image-view').innerHTML = `<div class="compare-grid" style="--cols:${columns}">${images.map(item => {
        const letter = letterOf(item); const rank = order.indexOf(letter);
        return `<button type="button" class="compare-card ${rank >= 0 ? 'ranked' : ''} ${item === ref ? 'viewing' : ''}" data-compare="${escapeHtml(item)}" data-image-holder title="${typeIndex() === 3 ? '点击加入或撤回排序' : '点击单图查看'}"><span class="compare-letter">${escapeHtml(letter)}</span>${rank >= 0 ? `<span class="rank-badge">第${rank+1}名</span>` : ''}<span class="compare-image"><img data-src-ref="${escapeHtml(item)}" alt="图片${escapeHtml(letter)}" draggable="false"></span><small>${escapeHtml(basename(item))}</small></button>`;
      }).join('') || '<p class="muted">本条没有可对比的图片。</p>'}</div>`;
      hydrateImages($('#image-view'));
      return;
    }

    if (!ref) { $('#image-view').innerHTML = ''; showMediaMessage('本条标注没有填写图片。请检查原表图片列。', false); return; }
    const offRow = !rowImages().includes(ref);
    $('#image-view').innerHTML = `<div class="image-frame" id="image-frame" data-image-holder><img id="main-image" alt="${escapeHtml(basename(ref))}" draggable="false"><div class="region-layer ${canDrawRegions() ? 'drawable' : ''}" id="region-layer"></div></div>${offRow ? `<div class="view-note">当前查看 ${escapeHtml(letterOf(ref))}，并非本条目标图片 <button type="button" data-action="back-to-row-image">回到本条图片</button></div>` : canDrawRegions() ? '<div class="view-note subtle">按住拖动框选缺陷区域</div>' : ''}`;
    loadImageInto($('#main-image'), ref, (ok) => {
      if (!ok) { showMediaMessage(`找不到图片「${basename(ref)}」。请点击“绑定图片文件夹”选择所在目录，系统会自动按文件名匹配。`, true); return; }
      fitImage(); renderRegions(); renderFacts();
    });
  }

  function renderStrip() {
    const images = groupImages();
    const rows = groupRows();
    $('#image-strip').innerHTML = images.map(ref => {
      const letter = letterOf(ref);
      const users = rows.filter(row => imageList(row).includes(ref));
      return `<div class="strip-item ${ref === state.viewImage ? 'viewing' : ''} ${rowImages().includes(ref) ? 'in-row' : ''}">
        <button type="button" class="strip-thumb" data-view-image="${escapeHtml(ref)}" data-image-holder aria-label="查看图片${escapeHtml(letter)}"><img data-src-ref="${escapeHtml(ref)}" alt="" draggable="false"><span>${escapeHtml(letter)}</span></button>
        <div class="strip-meta">
          <strong title="${escapeHtml(ref)}">${escapeHtml(letter)} · ${escapeHtml(basename(ref))}</strong>
          <div class="strip-rows">${users.map(row => `<button type="button" data-row="${row}" class="row-chip ${row === state.row ? 'current' : ''} ${state.completed[rowKey(row)] ? 'saved' : ''}" title="原表第 ${row} 行">${escapeHtml(TYPE_SHORT[typeIndex(row)])}${state.completed[rowKey(row)] ? ' ✓' : ''}</button>`).join('')}</div>
        </div>
      </div>`;
    }).join('') || '<p class="muted tiny">当前提示词没有图片。</p>';
    hydrateImages($('#image-strip'));
  }

  function renderFacts() {
    const ref = state.viewImage;
    const info = state.imageInfo[ref];
    $('#media-source-chip').textContent = info?.label || (state.folder.size ? '已绑定本地图' : '待加载');
    const facts = [
      ['文件', ref ? basename(ref) : '未填写'],
      ['编号', valueOf('id') || '未提供'],
      ['尺寸', info ? `${info.w} × ${info.h}` : '等待加载'],
      ['生成模型', valueOf('model') || '未提供'],
      ['当前条目', `${addedRecord() ? '新增' : '原表'}第 ${state.row} 行`],
      ['加载来源', info?.label || '待加载']
    ];
    $('#video-facts').innerHTML = facts.map(([label,value]) => `<div class="video-fact"><span>${label}</span><strong>${escapeHtml(value)}</strong></div>`).join('');
    const referenced = new Set(taskRows().flatMap(row => imageList(row).map(item => basename(item).toLowerCase())));
    const matched = [...state.folder.keys()].filter(key => referenced.has(key)).length;
    $('#media-binding').innerHTML = `${state.folder.size ? `<p>已绑定 ${state.folder.size} 个本地图片文件，匹配本表 ${matched} 张。</p>` : '<p>本地图片可绑定所在文件夹，自动按文件名匹配，不修改原表路径。</p>'}${state.workbook.media.length ? `<p>工作簿内嵌 ${state.workbook.media.length} 张图片。</p>` : ''}`;
  }

  function renderMedia() { renderPromptCard(); renderImageView(); renderStrip(); renderFacts(); }

  // ---------------------------------------------------------------- 打开条目、状态、撤销重做与写入
  function saveResume() {
    if (!state.workbook || !state.row) return;
    try { localStorage.setItem(RESUME_KEY + ':' + state.workbook.hash, JSON.stringify({ hash:state.workbook.hash, row:state.row })); } catch {}
  }
  function readResume() {
    try {
      if (!state.workbook) return null;
      const data = JSON.parse(localStorage.getItem(RESUME_KEY + ':' + state.workbook.hash) || localStorage.getItem(RESUME_KEY) || 'null');
      if (!data || !state.workbook || data.hash !== state.workbook.hash) return null;
      if (!taskRows().includes(Number(data.row))) return null;
      return data;
    } catch { return null; }
  }

  function openRow(row, { saved = false, review = false } = {}) {
    row = Number(row);
    if (!taskRows().includes(row) || (state.row && !saved && !saveDraft())) return false;
    const previousGroup = state.row ? groupKey() : null;
    state.row = row; state.errors = []; state.focusedField = null; state.activeBox = null;
    if (previousGroup !== groupKey() || !rowImages().includes(state.viewImage)) state.viewImage = rowImages()[0] || groupImages()[0] || null;
    state.mode = typeIndex() === 3 ? 'compare' : 'single';
    state.scrollRow = true;
    showView('work');
    renderWorkHeader();
    renderEditor();
    renderMedia();
    updateStatus();
    if ($('#insp-body')) $('#insp-body').scrollTop = 0;
    saveResume();
    if (review) { state.errors = validateRow(); renderEditor(); updateStatus(); }
    $('#tag-system-menu').hidden = true;
    live?.moved();
    return true;
  }

  function openGroup(row) {
    const rows = groupRows(row);
    return openRow(pendingQueue.first(rows));
  }

  function viewImage(ref, mode = 'single') {
    state.viewImage = ref; state.mode = mode; state.activeBox = null;
    renderImageView(); renderStrip(); renderFacts(); renderEditor();
  }

  function stepImage(offset) {
    const images = groupImages();
    if (!images.length) return;
    const index = images.indexOf(currentViewImage());
    viewImage(images[(index + offset + images.length) % images.length], 'single');
  }

  function switchAnnotation(offset) {
    const rows = groupRows().filter(row => !qc || !qc.hasBatch() || qc.isSampled(row) || row === state.row);
    const row = rows[rows.indexOf(state.row) + offset];
    return row !== undefined && openRow(row);
  }

  function updateStatus() {
    updateRecordSaveStatus();
    const images = rowImages().map(ref => letterOf(ref)).join('、');
    const status = $('#selection-status');
    if (status) status.textContent = `${addedRecord() ? '新增' : '原表'}第 ${state.row} 行 · ${typeOf(state.row)} · 图片 ${images || '未填写'}${state.coords ? ' · ' + state.coords : ''}`;
    const validation = $('#validation-count');
    if (validation) {
      validation.textContent = state.errors.length ? `⚠ ${state.errors.length} 项待修复` : '检查';
      validation.classList.toggle('has-errors', !!state.errors.length);
    }
    const badge = $('#stage-badge');
    if (badge) badge.textContent = state.row ? `${typeOf(state.row)} · 图 ${images || '—'}` : '';
  }

  function pushUndo(entry) {
    state.undo.push(entry);
    if (state.undo.length > 80) state.undo.shift();
    state.redo.length = 0;
  }
  function applyUndo(entry, side) {
    if (!taskRows().includes(entry.row)) return;
    if (state.row !== entry.row && !openRow(entry.row, { saved:true })) return;
    state.undoLock = true;
    try { setField(entry.role, entry[side], entry.row); }
    finally { state.undoLock = false; }
    renderEditor(); renderImageView(); updateStatus();
  }
  function undoStep() {
    const entry = state.undo.pop();
    if (!entry) { toast('没有可撤销的操作。'); return; }
    state.redo.push(entry);
    applyUndo(entry, 'before');
  }
  function redoStep() {
    const entry = state.redo.pop();
    if (!entry) { toast('没有可重做的操作。'); return; }
    state.undo.push(entry);
    applyUndo(entry, 'after');
  }

  function setField(role, value, row = state.row, quiet = false) {
    const address = fieldAddress(role, row);
    if (!address || cellReadOnly(address)) return false;
    const before = String(valueOf(role, row));
    if (before === String(value)) return false;
    const numeric = NUMERIC.includes(role) && String(value).trim() !== '' && Number.isFinite(Number(value));
    const newRecord = addedRecord(row);
    if (newRecord) {
      newRecord.cells[state.config.fields[role]] = { value:String(value), type:numeric ? 'n' : 'inlineStr' };
    } else {
      const original = dataSheet().cells.get(address)?.value || '';
      const key = patchKey(dataSheet(), address);
      if (String(value) === String(original) || (numeric && String(original).trim() !== '' && Number(value) === Number(original))) delete state.patches[key];
      else state.patches[key] = { sheet:state.config.sheet, path:dataSheet().path, address, value:String(value), type:numeric ? 'n' : 'inlineStr', original:String(original), role };
    }
    if (!state.undoLock && role !== 'status' && role !== 'best') pushUndo({ row, role, before, after:String(value) });
    if (role === 'ranking' && fieldAddress('best', row)) setField('best', bestName(row), row, true);
    if (quiet) return true;
    delete state.completed[rowKey(row)];
    delete state.groupCompleted[groupKey(row)];
    renderWorkHeader();
    scheduleSave();
    return true;
  }

  function inheritPrevious() {
    const rows = groupRows();
    const index = rows.indexOf(state.row);
    if (index <= 0) { toast('这是本组第一条，没有可复用的上一条。'); return; }
    const prev = rows[index - 1];
    if (!fieldAddress('tags') || cellReadOnly(fieldAddress('tags'))) { toast('当前未映射可编辑的标签列。'); return; }
    const val = String(valueOf('tags', prev)).trim();
    if (!val) { toast('上一条没有已选标签。'); return; }
    setField('tags', val);
    renderTagControls(); renderTagSummary();
    toast('已复用上一条的标签。');
  }

  // ---------------------------------------------------------------- 校验、抽屉、保存与跨提示词推进
  function validateRow(row = state.row) {
    const issues = [];
    const add = (role, message) => issues.push({ role, message, row });
    const type = TYPE_NAMES.indexOf(typeOf(row));
    const filled = (role) => String(valueOf(role, row)).trim() !== '';
    const need = (role, message) => { if (!state.config.fields[role]) add(role, `未映射${LABELS[role]}列`); else if (!filled(role)) add(role, message || `${LABELS[role]}未填写`); };
    const score = (role) => { need(role, `请选择${LABELS[role]}`); const value = Number(valueOf(role, row)); if (filled(role) && !(Number.isInteger(value) && value >= 1 && value <= 5)) add(role, `${LABELS[role]}应为1至5的整数`); return value; };
    const images = imageList(row);
    if (!state.config.fields.image) add('image', '未映射图片列'); else if (!images.length) add('image', '本条没有填写图片');
    if (type === 0) { const value = score('consistency'); if (value >= 1 && value < 5) need('mismatch', '低于5分时须写明缺失或错误的元素'); }
    if (type === 1) {
      const value = score('aesthetic');
      const regionText = String(valueOf('regions', row)).trim();
      const boxes = parseRegions(regionText);
      if (regionText && boxes.length !== regionText.split(/[;；\n]+/).filter(part => part.trim()).length) add('regions', '缺陷区域格式应为 x,y,宽,高，多个区域以分号分隔');
      if (boxes.some(box => box.some(n => n < 0 || n > 100) || box[2] <= 0 || box[3] <= 0)) add('regions', '缺陷区域坐标应在0至100之间');
      if ((value >= 1 && value <= 3) || boxes.length) need('defect', boxes.length ? '已框选缺陷区域，请填写缺陷说明' : '3分及以下须填写缺陷说明');
    }
    if (type === 2) {
      need('caption');
      const length = String(valueOf('caption', row)).replace(/\s/g,'').length;
      if (length && length < MIN_CAPTION) add('caption', `反推提示词不少于${MIN_CAPTION}字，当前${length}字`);
    }
    if (type === 3) {
      if (images.length < 2) add('image', '多图对比排序至少需要2张图片');
      const expected = images.map(ref => letterOf(ref, row));
      const order = rankingOrder(row);
      need('ranking', '请在对比视图中依次点击图片完成排序');
      if (order.length && (order.length !== expected.length || new Set(order).size !== order.length || !expected.every(letter => order.includes(letter)))) add('ranking', `排序须包含本条全部图片且不重复（${expected.join('、')}）`);
      need('reason');
      if (state.config.fields.best && order.length && String(valueOf('best', row)).trim() !== bestName(row)) add('best', `最佳图片应为排序第一名（${bestName(row) || order[0]}）`);
    }
    return issues;
  }

  function showDrawer(kind, query = '') {
    state.drawer = kind;
    $('#drawer').hidden = false;
    const header = `<div class="drawer-header"><h2>${{ rules:'标注规则', index:'词条索引', source:'原表字段', validation:'本条校验' }[kind]}</h2><button data-action="close-drawer">关闭</button></div>`;
    let content = '';
    if (kind === 'rules') {
      const rows = auxiliaryRows('rules');
      const fallbackRules = `<details class="rule-card" open><summary>I01 · 图文一致性评分</summary><p>逐项核对主体、数量、属性、场景与画风，低于 5 分时写明缺失或错误项。</p></details><details class="rule-card"><summary>I02 · 画面质量与缺陷框选</summary><p>在单图上按住拖动框选畸形/伪影区域，3 分及以下或已框选时必填缺陷说明。</p></details><details class="rule-card"><summary>I03 · 反推盲标与多图排序</summary><p>反推提示词仅据画面客观描述（≥15字）；对比排序按从好到差排定并写明比较理由。</p></details>`;
      content = `${valueOf('rule') ? `<div class="rule-card"><strong>📌 本条特殊要求</strong><p class="rule-row-note">${escapeHtml(valueOf('rule'))}</p></div>` : ''}<p class="muted">来源：${escapeHtml(state.config.rules || '工作台标准文生图标注规范')} · 快捷键 R 随时开关</p>${rows.slice(1).map((row,index) => `<details class="rule-card" ${index === 0 ? 'open' : ''}><summary>${escapeHtml(row[0]?.value || `规则${index+1}`)} · ${escapeHtml(row[1]?.value || '')}</summary>${row.map((cell,col) => `<p><strong>${escapeHtml(rows[0]?.[col]?.value || cell.address)}</strong><br>${escapeHtml(cell.value)}</p>`).join('')}</details>`).join('') || fallbackRules}`;
    }
    if (kind === 'index') {
      const rows = auxiliaryRows('index').slice(1).filter((row) => row.some((cell) => cell.value.includes(query)));
      content = `<p class="muted">来源：${escapeHtml(state.config.index || '未指定索引表')} · 点击插入说明字段，新增或编辑后随 Excel 导出</p><div class="index-entry-actions"><button class="tiny primary" type="button" data-action="new-sheet-term">＋ 新增索引词条</button></div><input class="drawer-search" id="index-search" placeholder="搜索词条" value="${escapeHtml(query)}">${rows.map((row) => {
        const rNum = Number(row[0]?.address?.match(/\d+$/)?.[0] || 0);
        return `<div class="index-entry"><h4>${escapeHtml(row[0]?.value)}</h4><p>${escapeHtml(row[1]?.value || '')}</p><p class="muted">${escapeHtml(row[2]?.value || '')}</p><div class="index-entry-actions"><button class="tiny" data-insert="${escapeHtml(row[1]?.value || row[0]?.value || '')}">插入标准说法</button>${rNum ? `<button class="tiny ghost" type="button" data-sheet-term-edit="${rNum}">✎ 编辑</button>` : ''}</div></div>`;
      }).join('') || '<p>暂无匹配词条。</p>'}`;
    }
    if (kind === 'source') content = `<p class="muted">${escapeHtml(state.config.sheet)} · 第 ${state.row} 行。未映射列只读，不改变原表内容。</p>${headerColumns().map((column) => `<div class="rule-card"><strong>${column.column}${state.row} · ${escapeHtml(column.label)}</strong><p>${escapeHtml(cellValue(dataSheet(), `${column.column}${state.row}`)) || '（空）'}${dataSheet().cells.get(`${column.column}${state.row}`)?.formula ? '（公式，只读）' : ''}</p></div>`).join('')}`;
    if (kind === 'validation') content = state.errors.length ? state.errors.map((issue) => `<button class="validation-item" data-error-role="${issue.role}">⚠ ${escapeHtml(issue.message)}<small>第 ${issue.row} 行 · ${LABELS[issue.role]}</small></button>`).join('') : '<p class="success">✓ 本条确定性校验通过。评分与描述合理性请结合规则复核。</p>';
    $('#drawer').innerHTML = header + content;
  }

  function normalizeRanking() {
    if (typeIndex() !== 3 || !fieldAddress('ranking') || cellReadOnly(fieldAddress('ranking'))) return;
    const normalized = rankingOrder().join('>');
    if (normalized !== String(valueOf('ranking'))) setField('ranking', normalized);
  }

  function completeRow() {
    normalizeRanking();
    if (qc) { qc.saveOnly(); return false; }
    state.errors = validateRow();
    if (state.errors.length) {
      state.checkedRows[rowKey()] = true;
      renderEditor(); updateStatus();
      toast(state.errors[0].message);
      flow.locate($(`[data-field="${state.errors[0].role}"]`));
      return false;
    }
    const wasSaved = state.completed[rowKey()];
    const previous = { ...state.patches };
    const previousAdded = JSON.parse(JSON.stringify(state.addedRows));
    if (fieldAddress('status') && !cellReadOnly(fieldAddress('status'))) setField('status', '已标注', state.row, true);
    state.completed[rowKey()] = true;
    delete state.checkedRows[rowKey()];
    if (!saveDraft()) {
      state.patches = previous; state.addedRows = previousAdded;
      if (!wasSaved) delete state.completed[rowKey()];
      renderEditor(); return false;
    }
    pendingQueue.resolve();
    syncFlagButton();
    renderWorkHeader();
    return true;
  }

  function saveAndAdvance() {
    if (qc) { qc.submit(); return; }
    if (!completeRow()) return;
    const next = pendingQueue.next();
    if (next !== undefined) {
      openRow(next, { saved:true });
      toast(`已保存，进入原表第 ${next} 行。`);
      return;
    }
    if (pendingQueue.hasFlags()) { showFlagged(); return; }
    showView('preview');
    renderPreview();
    toast('全部条目已保存，可以导出 Excel。');
  }

  function completeGroup() {
    const rows = groupRows();
    const invalid = rows.find(row => validateRow(row).length || !state.completed[rowKey(row)]);
    if (invalid) {
      openRow(invalid, { review:true });
      toast('请先填写并保存每条标注，再完成当前提示词。');
      return;
    }
    const key = groupKey(); state.groupCompleted[key] = true;
    if (!saveDraft()) { delete state.groupCompleted[key]; return; }
    renderWorkHeader();
    toast('当前提示词已完成标注，可切换到下一组提示词。');
  }

  // ---------------------------------------------------------------- 新增、复制、删除
  function requiredNewFields(type) {
    const roles = ['image'];
    if (type !== state.config.defaultType || state.config.fields.type) roles.push('type');
    roles.push(...[['consistency','mismatch'],['aesthetic','defect'],['caption'],['ranking','reason']][TYPE_NAMES.indexOf(type)]);
    return roles;
  }

  function addAnnotation({ type, images, copy }) {
    const missing = requiredNewFields(type).filter(role => !state.config.fields[role]);
    if (dataSheet().protected || missing.length) {
      const message = dataSheet().protected ? '受保护的工作表不能追加标注。' : `原表缺少映射列：${missing.map(role => LABELS[role]).join('、')}，请先调整映射。`;
      $('#new-annotation-error').textContent = message; toast(message); return false;
    }
    const sourceRow = state.row;
    const groupFirst = groupRows()[0];
    const row = Math.max(state.config.header, ...dataSheet().rows, ...state.addedRows.filter(record => record.path === dataSheet().path).map(record => record.row)) + 1;
    if (row > 1048576) { toast('已达到 Excel 最大行数，无法追加。'); return false; }
    const cells = {};
    const put = (role, value) => { if (state.config.fields[role]) cells[state.config.fields[role]] = { value:String(value), type:NUMERIC.includes(role) && String(value).trim() !== '' ? 'n' : 'inlineStr' }; };
    for (const role of ['id','prompt','negative','model']) put(role, valueOf(role, groupFirst));
    const sameType = [...groupRows(), ...taskRows()].find(candidate => typeOf(candidate) === type && String(valueOf('rule', candidate)).trim());
    put('rule', sameType ? valueOf('rule', sameType) : '');
    put('image', images.join(';')); put('type', type); put('status', '待处理');
    if (copy) for (const role of ['consistency','mismatch','aesthetic','regions','defect','caption','ranking','best','reason','tags']) if (valueOf(role, sourceRow) !== '') put(role, valueOf(role, sourceRow));
    state.addedRows.push({ path:dataSheet().path, sheet:dataSheet().name, row, cells, groupIdentity:groupKey(sourceRow).split('|').slice(1).join('|'), styleRow:sourceRow });
    delete state.groupCompleted[groupKey(sourceRow)];
    openRow(row);
    scheduleSave();
    return true;
  }

  function openNewDialog() {
    $('#new-annotation-error').textContent = '';
    const images = groupImages();
    $('#new-annotation-image').innerHTML = images.map(ref => `<option value="${escapeHtml(ref)}" ${ref === state.viewImage ? 'selected' : ''}>${escapeHtml(letterOf(ref))} · ${escapeHtml(basename(ref))}</option>`).join('');
    updateNewDialog();
    $('#new-annotation-dialog').showModal();
  }
  function updateNewDialog() {
    const ranking = $('#new-annotation-type').value === TYPE_NAMES[3];
    $('#new-image-field').hidden = ranking;
    $('#new-annotation-note').textContent = ranking ? `多图对比排序包含当前提示词的全部 ${groupImages().length} 张图片。` : '新标注从所选图片开始，之后可在底部缩略图区切换查看。';
  }
  function createAnnotation() {
    const type = $('#new-annotation-type').value;
    const images = type === TYPE_NAMES[3] ? groupImages() : [$('#new-annotation-image').value].filter(Boolean);
    if (type === TYPE_NAMES[3] && images.length < 2) { $('#new-annotation-error').textContent = '当前提示词不足 2 张图片，无法新增排序。'; return; }
    if (!images.length) { $('#new-annotation-error').textContent = '请选择图片。'; return; }
    if (addAnnotation({ type, images, copy:false })) $('#new-annotation-dialog').close();
  }
  function deleteAnnotation() {
    const row = state.row;
    const sheet = dataSheet();
    const added = addedRecord();
    if (!confirm(added ? '删除当前标注？' : `删除当前标注？导出副本将清空「${sheet.name}」第 ${row} 行的内容，其他行仍在原坐标。`)) return;
    const siblings = groupRows(); const position = siblings.indexOf(row);
    const fallback = siblings[position - 1] ?? siblings[position + 1];
    const key = groupKey();
    if (added) state.addedRows = state.addedRows.filter(record => record !== added);
    else {
      state.deletedRows.push({ path:sheet.path, sheet:sheet.name, row });
      for (const patch of Object.values(state.patches)) if (patch.path === sheet.path && Number(patch.address.match(/\d+$/)[0]) === row) delete state.patches[patchKey(sheet, patch.address)];
    }
    delete state.completed[rowKey(row)];
    delete state.checkedRows[rowKey(row)];
    delete state.groupCompleted[key];
    state.row = null;
    if (fallback) openRow(fallback); else showList();
    saveDraft();
  }

  // ---------------------------------------------------------------- 回写预览与导出
  function renderPreview() { board.render(); }

  function appendWorksheetRows(xml, records, sheet) {
    const prefix = xml.match(/<([\w]+:)worksheet\b/)?.[1] || '';
    const rows = records.sort((a,b) => a.row - b.row).map(record => {
      const cells = Object.entries(record.cells).sort(([a],[b]) => columnNumber(a) - columnNumber(b)).map(([column,cell]) => {
        const source = nodes(sheet.doc,'c').find(node => node.getAttribute('r') === `${column}${record.styleRow}`);
        const style = source?.getAttribute('s');
        const body = cell.type === 'n' ? `<${prefix}v>${escapeXml(cell.value)}</${prefix}v>` : `<${prefix}is><${prefix}t xml:space="preserve">${escapeXml(cell.value)}</${prefix}t></${prefix}is>`;
        return `<${prefix}c r="${column}${record.row}" t="${cell.type}"${style ? ` s="${style}"` : ''}>${body}</${prefix}c>`;
      }).join('');
      return `<${prefix}row r="${record.row}">${cells}</${prefix}row>`;
    }).join('');
    xml = xml.replace(new RegExp(`</${prefix}sheetData>`), () => `${rows}</${prefix}sheetData>`);
    const lastRow = Math.max(...records.map(record => record.row));
    const maxColumn = Math.max(...[...sheet.cells.keys()].map(address => columnNumber(address.match(/[A-Z]+/)[0])), ...records.flatMap(record => Object.keys(record.cells).map(columnNumber)));
    let column = ''; for (let remaining = maxColumn; remaining > 0; remaining = Math.floor((remaining - 1) / 26)) column = String.fromCharCode(65 + (remaining - 1) % 26) + column;
    const dimension = xml.match(/<(?:[\w]+:)?dimension\b[^>]*\bref="([^"]+)"[^>]*\/?\s*>/);
    if (dimension) { const first = dimension[1].split(':')[0]; xml = xml.replace(dimension[0], () => dimension[0].replace(dimension[1], `${first}:${column}${lastRow}`)); }
    return xml;
  }

  function extendDataRanges(parts, sheet, records) {
    const lastRow = Math.max(...records.map(record => record.row));
    const lastOriginal = Math.max(...sheet.populatedRows);
    const extend = (xml) => xml.replace(/(<(?:[\w]+:)?(?:table|autoFilter)\b[^>]*\bref=")([A-Z]+\d+):([A-Z]+)(\d+)(")/g, (whole,opening,first,column,end,closing) => Number(end) === lastOriginal ? `${opening}${first}:${column}${lastRow}${closing}` : whole);
    parts[sheet.path] = fflate.strToU8(extend(fflate.strFromU8(parts[sheet.path])));
    for (const relation of readRelationships(parts, relationsPath(sheet.path)).values()) {
      if (!relation.type.endsWith('/table')) continue;
      const path = sourcePath(sheet.path, relation.target);
      const xml = fflate.strFromU8(parts[path]);
      if (nodes(parseXml(xml),'table').some(node => Number(node.getAttribute('totalsRowCount')) > 0)) throw new Error('带汇总行的 Excel 表格暂不支持自动追加，请先转为普通数据区域');
      parts[path] = fflate.strToU8(extend(xml));
    }
  }

  function patchCellXml(xml, patch) {
    const address = patch.address;
    const expression = new RegExp(`(<((?:[\\w]+:)?c)\\b(?=[^>]*\\br=["']${address}["'])[^>]*?)(?:\\s*\\/>|>[\\s\\S]*?<\\/\\2>)`);
    const match = xml.match(expression);
    const prefix = match ? match[2].includes(':') ? match[2].split(':')[0] + ':' : '' : (xml.match(/<([\w]+:)row\b/)?.[1] || '');
    const content = patch.type === 'n' ? `<${prefix}v>${escapeXml(patch.value)}</${prefix}v>` : `<${prefix}is><${prefix}t xml:space="preserve">${escapeXml(patch.value)}</${prefix}t></${prefix}is>`;
    if (match) {
      const opening = match[1].replace(/\s+t\s*=\s*["'][^"']*["']/,'');
      return xml.replace(expression, () => `${opening} t="${patch.type}">${content}</${match[2]}>`);
    }
    const rowNumber = address.match(/\d+/)[0];
    const rowExpression = new RegExp(`(<((?:[\\w]+:)?row)\\b(?=[^>]*\\br=["']${rowNumber}["'])[^>]*>)([\\s\\S]*?)(<\\/\\2>)`);
    const row = xml.match(rowExpression);
    if (!row) throw new Error(`找不到原始行 ${rowNumber}，未写入`);
    const newCell = `<${prefix}c r="${address}" t="${patch.type}">${content}</${prefix}c>`;
    const next = [...row[3].matchAll(/<(?:[\w]+:)?c\b[^>]*\br=["']([A-Z]+)\d+["']/g)].find((cell) => columnNumber(cell[1]) > columnNumber(address.match(/[A-Z]+/)[0]));
    const inner = next ? row[3].slice(0, next.index) + newCell + row[3].slice(next.index) : row[3] + newCell;
    return xml.replace(rowExpression, () => row[1] + inner + row[4]);
  }

  function findExportIssues() {
    const out = [];
    for (const row of taskRows()) {
      const errors = validateRow(row);
      if (errors.length) { out.push({row, errors, role:errors[0].role, message:errors[0].message}); continue; }
      if (state.completed[rowKey(row)]) continue;
      const patch = Object.values(state.patches).find(item=>item.path === dataSheet().path && Number(item.address.match(/\d+$/)[0]) === row);
      out.push({row, errors:[], role:patch?.role || MAIN_FIELD[typeIndex(row)], message:'内容尚未保存，请确认后点击右下角“保存”'});
    }
    return out;
  }
  function issueRowLabel(row) { return `${valueOf('id',row) || '提示词'} · ${typeOf(row)}`; }
  function showExportIssues(title, issues) {
    if (!issues.length) return;
    const unsaved = issues.filter(issue=>!issue.errors.length).length; const invalid = issues.length-unsaved;
    window.FramewordsIssues.show({
      title:`${title}（${issues.length} 条）`,
      intro:`${[invalid ? `${invalid} 条有必填项或格式问题` : '',unsaved ? `${unsaved} 条已填写但还没保存` : ''].filter(Boolean).join('，')}。点“定位”跳到对应条目和字段，改好后点“保存并下一条”。`,
      items:issues.map(issue=>({ title:`第${issue.row}行 · ${issueRowLabel(issue.row)}`, badge:issue.errors.length ? '待修改' : '未保存', detail:issue.errors.length ? issue.errors.map(error=>`${LABELS[error.role] || '内容'}：${error.message}`).join('；') : '内容已填写，定位后确认并保存', locate:()=>locateExportIssue(issue) })),
      fixes:[{ text:'定位第一条', primary:true, run:()=>locateExportIssue(issues[0]) }]
    });
  }
  // 在指定行写入字段，不改变该行“已保存”和整组“已完成”状态（用于批量整理标签）。
  function setFieldAt(role,row,value) {
    const keep = { row:state.row, completed:{...state.completed}, group:{...state.groupCompleted} };
    state.row = row; setField(role,value); state.row = keep.row;
    state.completed = keep.completed; state.groupCompleted = keep.group;
    if (state.row && state.view === 'work') renderWorkHeader();
  }
  function needMapping(title,detail) {
    window.FramewordsIssues.show({ title, intro:detail, fixes:[{ text:'去调整映射', primary:true, run:()=>{ showView('mapping'); renderMapping(); } }] });
  }


  function locateExportIssue(issue) {
    if (!openRow(issue.row)) return;
    state.errors = issue.errors; renderEditor(); updateStatus();
    $('#drawer').hidden = true;
    const address = fieldAddress(issue.role);
    toast(`请处理「${state.config.sheet}」${address || '字段映射'} · ${LABELS[issue.role] || '标注内容'}：${issue.message}。`, { guidance:true, duration:8000 });
    requestAnimationFrame(() => {
      const target = $(`[data-field="${issue.role}"]`) || $('#save-next-btn');
      if (!target) return;
      target.scrollIntoView({ block:'center' }); target.focus({ preventScroll:true });
      target.classList.add('export-field-attention');
      target.addEventListener('input', () => target.classList.remove('export-field-attention'), { once:true });
    });
  }

  function exportWorkbook() {
    if (Object.keys(state.workbook.parts).some((name) => name.startsWith('_xmlsignatures/'))) { toast('此工作簿带数字签名，当前原型不修改签名文件。'); return; }
    try {
      const issues = findExportIssues();
      if (issues.length) { showExportIssues('请先处理以下标注', issues); return; }
      const parts = buildExportParts();
      const bytes = fflate.zipSync(parts, { level:1 });
      const url = URL.createObjectURL(new Blob([bytes], { type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      const anchor = document.createElement('a'); anchor.href = url; anchor.download = state.workbook.fileName.replace(/\.xlsx$/i,'') + '_标注结果.xlsx'; anchor.click();
      setTimeout(() => URL.revokeObjectURL(url), 30000);
      toast('Excel 已生成，可在浏览器下载列表查看。');
    } catch (error) { toast(`导出失败：${error.message}`); }
  }

  function buildExportParts(extraPatches = []) {
    const patches = [...Object.values(state.patches), ...extraPatches];
    const parts = { ...state.workbook.parts };
    const paths = [...new Set([...patches.map(patch => patch.path), ...state.addedRows.map(record => record.path), ...state.deletedRows.map(record => record.path)])];
    for (const path of paths) {
      let xml = fflate.strFromU8(parts[path]);
      patches.filter((patch) => patch.path === path).forEach((patch) => { xml = patchCellXml(xml, patch); });
      const deleted = state.deletedRows.filter(record => record.path === path);
      if (deleted.length) {
        const document = parseXml(xml);
        const rowNumbers = new Set(deleted.map(record => String(record.row)));
        for (const row of document.getElementsByTagNameNS('*','row')) if (rowNumbers.has(row.getAttribute('r'))) row.replaceChildren();
        xml = new XMLSerializer().serializeToString(document);
      }
      const appended = state.addedRows.filter(record => record.path === path);
      const sheet = state.workbook.sheets.find(item => item.path === path);
      if (appended.length) xml = appendWorksheetRows(xml, appended, sheet);
      parseXml(xml); parts[path] = fflate.strToU8(xml);
      if (appended.length) extendDataRanges(parts, sheet, appended);
    }
    applyDropdowns(parts);
    exportTermEdits(parts);
    tagSystem.exportSheet(parts);
    return parts;
  }

  // ---------------------------------------------------------------- 打分、框选、排序、绑定与分隔条拖拽
  function insertText(text, role) {
    const target = role || state.focusedField || TEXT_FIELD[typeIndex()];
    if (!fieldAddress(target) || cellReadOnly(fieldAddress(target))) { toast('当前内容没有可写入的原表列，请先核对映射。'); return; }
    const current = String(valueOf(target));
    setField(target, current + (current && !/[\s；;，,：:]$/.test(current) ? '；' : '') + text);
    renderEditor();
    requestAnimationFrame(() => {
      const field = $(`[data-field="${target}"]`);
      if (field?.setSelectionRange) { field.focus(); field.setSelectionRange(field.value.length, field.value.length); }
    });
  }

  function setScore(role, value) {
    if (!fieldAddress(role) || cellReadOnly(fieldAddress(role))) return;
    setField(role, String(value));
    state.errors = [];
    renderEditor(); updateStatus();
  }

  function toggleRanking(ref) {
    if (typeIndex() !== 3) { viewImage(ref, 'single'); return; }
    if (!fieldAddress('ranking') || cellReadOnly(fieldAddress('ranking'))) { toast('排序结果列不可写。'); return; }
    const letter = letterOf(ref);
    const order = rankingOrder();
    const next = order.includes(letter) ? order.filter(item => item !== letter) : [...order, letter];
    setField('ranking', next.join('>'));
    state.errors = [];
    renderEditor(); renderImageView(); updateStatus();
    if (next.length === rowImages().length && !order.includes(letter)) toast(`排序完成：${next.join(' > ')}，最佳图片已填入 ${next[0]}。请补充排序理由。`);
  }

  function writeRegions(boxes) {
    setField('regions', formatRegions(boxes));
    state.errors = [];
    renderEditor(); renderRegions(); updateStatus();
  }

  function startRegionDraw(event) {
    const layer = event.target.closest('#region-layer');
    if (!layer || !canDrawRegions() || event.button !== 0) return;
    const existing = event.target.closest('[data-region-box]');
    if (existing) { state.activeBox = Number(existing.dataset.regionBox); renderRegions(); renderEditor(); return; }
    event.preventDefault();
    const bounds = layer.getBoundingClientRect();
    const point = (pointer) => [Math.max(0, Math.min(100, (pointer.clientX - bounds.left) / bounds.width * 100)), Math.max(0, Math.min(100, (pointer.clientY - bounds.top) / bounds.height * 100))];
    const [x0,y0] = point(event);
    const draft = document.createElement('div'); draft.className = 'region-box drafting'; layer.append(draft);
    let box = [x0, y0, 0, 0];
    const move = (pointer) => {
      const [x1,y1] = point(pointer);
      box = [Math.min(x0,x1), Math.min(y0,y1), Math.abs(x1 - x0), Math.abs(y1 - y0)];
      Object.assign(draft.style, { left:`${box[0]}%`, top:`${box[1]}%`, width:`${box[2]}%`, height:`${box[3]}%` });
    };
    layer.setPointerCapture(event.pointerId);
    layer.addEventListener('pointermove', move);
    layer.addEventListener('lostpointercapture', () => {
      layer.removeEventListener('pointermove', move); draft.remove();
      if (box[2] < 1 || box[3] < 1) return;
      const boxes = parseRegions(valueOf('regions')); boxes.push(box); state.activeBox = boxes.length - 1;
      writeRegions(boxes);
      toast(`已添加区域${boxes.length}，可在右侧填写缺陷说明。`);
    }, { once:true });
  }

  function bindImageFiles(files) {
    let count = 0;
    for (const file of files) {
      if (!/^image\//.test(file.type) && !/\.(png|jpe?g|webp|gif|bmp|svg)$/i.test(file.name)) continue;
      const url = URL.createObjectURL(file);
      state.urls.set(`local:${file.webkitRelativePath || file.name}:${count}`, url);
      state.folder.set(file.name.toLowerCase(), url);
      if (file.webkitRelativePath) {
        const parts = file.webkitRelativePath.replaceAll('\\','/').toLowerCase().split('/');
        for (let index = 1; index < parts.length; index++) state.folderPaths.set(parts.slice(index).join('/'), url);
      }
      count++;
    }
    state.imageInfo = {}; state.resolved.clear();
    if (state.view === 'work') renderMedia();
    const referenced = new Set(state.workbook ? taskRows().flatMap(row => imageList(row).map(item => basename(item).toLowerCase())) : []);
    toast(`已绑定 ${count} 张图片，匹配本表 ${[...referenced].filter(name => state.folder.has(name)).length} 张。原图片列未修改。`);
  }

  // 引导弹窗与尺寸拖拽
  function todayKey() {
    const now = new Date();
    return `${now.getFullYear()}-${String(now.getMonth()+1).padStart(2,'0')}-${String(now.getDate()).padStart(2,'0')}`;
  }
  function openGuide() { const d = $('#guide-dialog'); if (d && !d.open) d.showModal(); }
  function closeGuide(mode) {
    $('#guide-dialog')?.close();
    try { if (mode === 'today') localStorage.setItem(GUIDE_DAY_KEY, todayKey()); else localStorage.setItem(GUIDE_KEY, '1'); } catch {}
  }
  function maybeShowGuide() {
    try { if (localStorage.getItem(GUIDE_KEY) === '1' || localStorage.getItem(GUIDE_DAY_KEY) === todayKey()) return; } catch { return; }
    if (state.guideShown) return;
    state.guideShown = true;
    setTimeout(openGuide, 700);
  }

  function setupSplit() {
    const split = $('#wb-split'); const body = $('#wb-body');
    if (!split || !body) return;
    const apply = width => { body.style.setProperty('--inspector-width', `${Math.max(320, Math.min(560, Math.round(width)))}px`); fitImage(); };
    try { const saved = Number(JSON.parse(localStorage.getItem(PREF_KEY) || 'null')?.inspectorWidth); if (saved) apply(saved); } catch {}
    split.addEventListener('pointerdown', event => {
      event.preventDefault();
      const startX = event.clientX; const startWidth = $('#inspector')?.offsetWidth || 368;
      split.setPointerCapture(event.pointerId);
      const move = pointer => apply(startWidth + (document.body.dataset.inspector === 'left' ? 1 : -1) * (pointer.clientX - startX));
      const end = () => {
        split.removeEventListener('pointermove', move);
        try { localStorage.setItem(PREF_KEY, JSON.stringify({ inspectorWidth:$('#inspector')?.offsetWidth || 368 })); } catch {}
      };
      split.addEventListener('pointermove', move);
      split.addEventListener('lostpointercapture', end, { once:true });
    });
  }

  function setupStageResize() {
    const handle = $('#video-resize'); const stage = $('#image-stage');
    if (!handle || !stage) return;
    const apply = height => {
      const max = Math.max(180, stage.parentElement.clientHeight - 220);
      stage.style.flex = `0 0 ${Math.max(150, Math.min(max, Math.round(height)))}px`;
      fitImage();
    };
    handle.addEventListener('pointerdown', event => {
      event.preventDefault();
      const startY = event.clientY; const startH = stage.getBoundingClientRect().height;
      handle.setPointerCapture(event.pointerId);
      const move = pointer => apply(startH + (pointer.clientY - startY));
      handle.addEventListener('pointermove', move);
      handle.addEventListener('lostpointercapture', () => handle.removeEventListener('pointermove', move), { once:true });
    });
    handle.addEventListener('dblclick', () => { stage.style.flex = '1 1 auto'; fitImage(); toast('图片区域已恢复自适应高度。'); });
    new ResizeObserver(() => { if (state.view === 'work') fitImage(); }).observe(stage);
  }

  function exportT2iFormat(format) {
    const IO = window.FramewordsIO;
    if (!IO || !state.workbook) return;
    const issues = findExportIssues();
    if (issues.length) { showExportIssues('请先处理以下标注', issues); return; }
    const base = state.workbook.fileName.replace(/\.(xlsx|jsonl|json|csv)$/i, '');
    const rows = taskRows();
    const annotator = IO.getAnnotator();
    if (format === 'jsonl-meta') {
      const lines = rows.filter((r) => typeIndex(r) !== 3).map((r) => JSON.stringify({
        id: valueOf('id', r),
        file_name: imageList(r)[0] || '',
        task_type: typeOf(r),
        prompt: valueOf('prompt', r),
        negative_prompt: valueOf('negative', r) || undefined,
        model: valueOf('model', r) || undefined,
        consistency_score: valueOf('consistency', r) !== '' ? Number(valueOf('consistency', r)) : undefined,
        mismatch: valueOf('mismatch', r) || undefined,
        aesthetic_score: valueOf('aesthetic', r) !== '' ? Number(valueOf('aesthetic', r)) : undefined,
        defect_regions: parseRegions(valueOf('regions', r)),
        defect_note: valueOf('defect', r) || undefined,
        caption: valueOf('caption', r) || undefined,
        problem_tags: splitTags(valueOf('tags', r)),
        annotator: annotator || undefined,
      }));
      IO.downloadBlob(new Blob([lines.join('\n') + '\n'], { type: 'application/x-ndjson;charset=utf-8' }), `${base}_metadata.jsonl`);
      toast(`已导出 ${lines.length} 条图文训练元数据 (metadata.jsonl)。`);
      return;
    }
    if (format === 'jsonl-dpo') {
      const pairs = [];
      for (const r of rows.filter((row) => typeIndex(row) === 3)) {
        const order = rankingOrder(r).map((l) => refOfLetter(l, r)).filter(Boolean);
        for (let i = 0; i < order.length; i++) {
          for (let j = i + 1; j < order.length; j++) {
            pairs.push(JSON.stringify({
              id: valueOf('id', r),
              prompt: valueOf('prompt', r),
              chosen: order[i],
              rejected: order[j],
              ranking: valueOf('ranking', r),
              reason: valueOf('reason', r),
              problem_tags: splitTags(valueOf('tags', r)),
              annotator: annotator || undefined,
            }));
          }
        }
      }
      if (!pairs.length) { toast('当前没有已完成排序的多图对比条目，无法生成 DPO 偏好对。'); return; }
      IO.downloadBlob(new Blob([pairs.join('\n') + '\n'], { type: 'application/x-ndjson;charset=utf-8' }), `${base}_dpo_ranking.jsonl`);
      toast(`已生成并导出 ${pairs.length} 组多图偏好训练对 (dpo.jsonl)。`);
      return;
    }
    if (format === 'csv') {
      const cols = headerColumns();
      const csvRows = [cols.map((c) => c.label || c.column)];
      for (const r of rows) csvRows.push(cols.map((c) => cellValue(dataSheet(), `${c.column}${r}`)));
      IO.downloadBlob(new Blob([IO.toCsvString(csvRows)], { type: 'text/csv;charset=utf-8' }), `${base}_评测结果.csv`);
      toast('已导出 UTF-8 CSV 评测表。');
    }
  }

  function routeAction(action) {
    const actions = {
      import:() => {
        if (QC_MODE || !window.FramewordsIO) { showView('import'); renderImport(); return; }
        window.FramewordsIO.openImportModal('t2i', {
          currentFileName: state.workbook?.fileName || '',
          onPickFile: (file) => file ? importTaskFile(file) : $('#excel-file').click(),
          onPickMedia: () => $('#media-import-files').click(),
          onDropFiles: importDroppedFiles,
          onBindFolder: () => $('#image-folder')?.click(),
          onOpenMapping: () => { if (state.workbook) { showView('mapping'); renderMapping(); } },
          onLoadDemo: () => loadDemo({ silent: true, restoreWork: true }),
        });
      },
      'choose-file':() => $('#excel-file').click(),
      'choose-media':() => $('#media-import-files').click(),
      demo:() => loadDemo({ silent: true, restoreWork: true }),
      mapping:() => { showView('mapping'); renderMapping(); },
      'auto-map':() => { autoMapFields(); renderMapping(); toast('已按表头名称重新匹配，请核对列地图。'); },
      'confirm-mapping':() => confirmMapping(false),
      'confirm-start':() => confirmMapping(true),
      list:showList,
      work:() => { if (!state.workbook) return; if (state.row && taskRows().includes(state.row)) showView('work'); else routeAction('resume'); },
      preview:() => { if (!state.workbook) return; if (qc) qc.showReport(); else { showView('preview'); renderPreview(); } },
      download:exportWorkbook,
      inherit:inheritPrevious,
      'toggle-flag':toggleRowFlag,
      guide:openGuide, 'close-guide':() => closeGuide('forever'), 'guide-today':() => closeGuide('today'),
      'batch-complete':batchComplete, 'batch-clear':() => { state.selected.clear(); renderList(); },
      'resume-last':() => {
        const data = readResume();
        if (!data) { toast('还没有可以恢复的位置。'); return; }
        if (openRow(Number(data.row), { saved:true })) toast(`已回到上次：第 ${data.row} 行`);
      },
      resume:() => {
        const rows = taskRows();
        const row = pendingQueue.first(rows);
        if (row !== undefined) openRow(row, { saved:true });
      },
      terms:openTermMenu, 'close-terms':() => $('#term-menu')?.hidePopover(),
      'new-sheet-term':() => openSheetTermEditor(0), 'close-term-dialog':() => $('#term-dialog')?.close(),
      tags:openTagControls, 'close-tags':() => { $('#tag-system-menu').hidden = true; },
      'new-custom-tag':() => tagSystem.openAdd([]), 'close-custom-tag':() => $('#custom-tag-dialog')?.close(),
      rules:() => showDrawer('rules'), index:() => showDrawer('index'), source:() => showDrawer('source'), 'close-drawer':() => { $('#drawer').hidden = true; },
      'previous-record':() => switchAnnotation(-1), 'next-record':() => switchAnnotation(1),
      save:saveDraft, complete:completeGroup, 'save-record':completeRow, 'save-next':saveAndAdvance,
      'new-record':openNewDialog, 'cancel-new':() => $('#new-annotation-dialog').close(), 'confirm-new':createAnnotation,
      'copy-record':() => addAnnotation({ type:typeOf(state.row), images:rowImages(), copy:true }),
      'delete-record':deleteAnnotation,
      validate:() => { state.errors = validateRow(); renderEditor(); updateStatus(); showDrawer('validation'); },
      'retry-media':() => { state.resolved.clear(); renderMedia(); },
      'bind-folder':() => $('#image-folder').click(), 'bind-files':() => $('#image-files').click(),
      'mode-single':() => { state.mode = 'single'; renderImageView(); renderEditor(); },
      'mode-compare':() => { state.mode = 'compare'; renderImageView(); renderEditor(); },
      'prev-image':() => stepImage(-1), 'next-image':() => stepImage(1),
      'toggle-boxes':() => { state.showBoxes = !state.showBoxes; renderImageView(); },
      'toggle-strip-panel':() => {
        state.showStripPanel = !state.showStripPanel;
        if ($('#strip-panel')) $('#strip-panel').hidden = !state.showStripPanel;
        $('#strip-toggle-btn')?.classList.toggle('active', state.showStripPanel);
        if (state.showStripPanel) renderStrip();
        fitImage();
      },
      'back-to-row-image':() => viewImage(rowImages()[0], 'single'),
      'clear-ranking':() => { setField('ranking', ''); renderEditor(); renderImageView(); updateStatus(); },
      'prev-group':() => {
        const groups = navGroups(); const idx = groups.findIndex(r => groupKey(r) === groupKey());
        if (idx > 0) openGroup(groups[idx - 1]);
      },
      'next-group':() => {
        const groups = navGroups(); const idx = groups.findIndex(r => groupKey(r) === groupKey());
        if (idx >= 0 && groups[idx + 1] !== undefined) openGroup(groups[idx + 1]);
      },
      next:() => {
        const groups = navGroups(); const idx = groups.findIndex(r => groupKey(r) === groupKey());
        if (idx >= 0 && groups[idx + 1] !== undefined) openGroup(groups[idx + 1]);
        else toast('已经是最后一组提示词。');
      }
    };
    actions[action]?.();
  }

  function setupEvents() {
    setupComparePan();
    $('#toast').addEventListener('mouseenter', () => clearTimeout(state.toastTimer));
    $('#toast').addEventListener('mouseleave', () => {
      clearTimeout(state.toastTimer);
      state.toastTimer = setTimeout(() => { $('#toast').hidden = true; }, Number($('#toast').dataset.duration) || 5000);
    });
    $('#term-edit-form')?.addEventListener('submit', event => { event.preventDefault(); saveSheetTermEditor(); });
    $('#term-form')?.addEventListener('submit', event => {
      event.preventDefault();
      const input = $('#term-input');
      addTerm(input?.value);
      if (input) input.value = '';
    });

    document.addEventListener('click', (event) => {
      const target = event.target.closest('button,[data-row]');
      if (!target) return;
      if (target.dataset.ioExport) { exportT2iFormat(target.dataset.ioExport); return; }
      if (target.dataset.previewSheet !== undefined) { state.mappingPreview = target.dataset.previewSheet; renderMapping(); return; }
      if (target.dataset.previewSource) { const name = state.config[target.dataset.previewSource]; if (name) { state.mappingPreview = name; renderMapping(); } return; }
      if (target.dataset.sheetTermEdit) { openSheetTermEditor(Number(target.dataset.sheetTermEdit)); return; }
      if (target.dataset.action) {
        if (target.closest('#record-menu')) $('#record-menu').hidePopover();
        routeAction(target.dataset.action);
      }
      if (target.dataset.row && !event.target.closest('.pick')) {
        openRow(Number(target.dataset.row), { review:target.hasAttribute('data-review-issue') });
        if (target.dataset.openImage) viewImage(target.dataset.openImage, 'single');
      }
      if (target.dataset.filter) { state.filter = target.dataset.filter; renderList(); }
      if (target.dataset.queueMode) { state.queueMode = target.dataset.queueMode; renderList(); }
      if (target.dataset.term) useTerm(target.dataset.term);
      if (target.dataset.termUse) useTerm(target.dataset.termUse);
      if (target.dataset.termDel) removeTerm(target.dataset.termDel);
      if (target.dataset.insert !== undefined) insertText(target.dataset.insert);
      if (target.dataset.scoreRole) setScore(target.dataset.scoreRole, Number(target.dataset.score));
      if (target.dataset.promptChip) insertText(`缺失：${target.dataset.promptChip}`, 'mismatch');
      if (target.dataset.viewImage) viewImage(target.dataset.viewImage, 'single');
      if (target.dataset.compare) toggleRanking(target.dataset.compare);
      if (target.dataset.regionCite !== undefined) { state.activeBox = Number(target.dataset.regionCite); insertText(`区域${state.activeBox+1}：`, 'defect'); renderRegions(); }
      if (target.dataset.regionDelete !== undefined) { const boxes = parseRegions(valueOf('regions')); boxes.splice(Number(target.dataset.regionDelete), 1); state.activeBox = null; writeRegions(boxes); }
      if (target.dataset.errorRole) { $('#drawer').hidden = true; requestAnimationFrame(() => $(`[data-field="${target.dataset.errorRole}"]`)?.scrollIntoView({ block:'center' })); }
    });

    document.addEventListener('focusin', (event) => {
      if (TEXT_FIELD.includes(event.target.dataset?.field)) state.focusedField = event.target.dataset.field;
    });

    document.addEventListener('input', (event) => {
      const target = event.target;
      if (target.dataset.field) {
        if (setField(target.dataset.field, target.value)) {
          const wrap = target.closest('.excel-field');
          if (wrap) { wrap.classList.add('changed'); const b = wrap.querySelector('.badge-changed'); if (b) b.hidden = false; }
        }
        if (target.dataset.field === 'caption') {
          const count = $('.char-count'); const length = target.value.replace(/\s/g,'').length;
          if (count) { count.textContent = `已写 ${length} 字 · 不少于 ${MIN_CAPTION} 字`; count.classList.toggle('short', !!length && length < MIN_CAPTION); }
        }
        if (target.dataset.field === 'ranking') {
          renderImageView();
          const pills = $('#ranking-pills');
          if (pills) pills.innerHTML = rankingPillsHtml();
          const best = $('.best-inline');
          if (best) best.innerHTML = rankingOrder()[0] ? `★ 最佳：<b>${escapeHtml(valueOf('best') || bestName())}</b>` : '第1名自动写入最佳图';
        }
      }
      if (target.id === 'tag-search') {
        const query = target.value.trim();
        document.querySelectorAll('#tag-system-content .tag-node-row').forEach(label => { label.hidden = !!query && !label.textContent.includes(query); });
        document.querySelectorAll('#tag-system-content .tag-node').forEach(node => { node.hidden = !!query && ![...node.querySelectorAll('.tag-node-row')].some(label => !label.hidden); });
      }
      if (target.id === 'index-search') {
        const start = target.selectionStart; showDrawer('index', target.value);
        $('#index-search').focus(); $('#index-search').setSelectionRange(start, start);
      }
    });

    document.addEventListener('change', (event) => {
      const target = event.target;
      if (target.id === 'auto-skip-preflight') {
        try { localStorage.setItem('jianji-auto-skip-preflight', target.checked ? '1' : '0'); } catch {}
        return;
      }
      if (target.dataset.pick) {
        const row = Number(target.dataset.pick);
        if (target.checked) state.selected.add(row); else state.selected.delete(row);
        renderList(); return;
      }
      if (target.id === 'group-switch') { if (!openGroup(Number(target.value))) renderWorkHeader(); return; }
      if (target.id === 'new-annotation-type') { updateNewDialog(); return; }
      if (target.dataset.mapColumn) {
        const column = target.dataset.mapColumn;
        for (const [role,mapped] of Object.entries(state.config.fields)) if (mapped === column || (target.value && role === target.value)) delete state.config.fields[role];
        if (target.value) state.config.fields[target.value] = column;
        renderMapping(`[data-map-column="${column}"]`); return;
      }
      if (target.dataset.sheetRole || ['sheet-select','header-row','default-type'].includes(target.id)) {
        if (target.dataset.sheetRole) state.config[target.dataset.sheetRole] = target.value;
        if (target.id === 'sheet-select') { state.config.sheet = target.value; state.mappingPreview = ''; state.config.header = 1; state.row = null; autoMapFields(); }
        if (target.id === 'header-row') { state.config.header = Math.max(1, Math.trunc(Number(target.value)) || 1); autoMapFields(); }
        if (target.id === 'default-type') state.config.defaultType = target.value;
        renderMapping(`#${target.id}`); return;
      }
      if (target.dataset.field === 'ranking') { normalizeRanking(); state.errors = []; renderEditor(); renderImageView(); updateStatus(); }
      if (target.id === 'zoom') {
        state.zoom = target.value;
        state.comparePan = {x:0, y:0};
        if (state.mode === 'compare') applyCompareZoom();
        else { $('#image-stage').classList.toggle('zoomed', state.zoom !== 'fit'); fitImage(); }
      }
    });

    document.addEventListener('pointerdown', startRegionDraw);
    $('#excel-file').addEventListener('change', async (event) => { const file = event.target.files[0]; if (file) await importTaskFile(file); event.target.value = ''; });
    $('#media-import-files').addEventListener('change', event => {
      importDroppedFiles(Array.from(event.target.files));
      event.target.value = '';
    });
    document.addEventListener('dragover', (event) => { if (state.view === 'import') { event.preventDefault(); $('#drop-zone')?.classList.add('drag-over'); } });
    document.addEventListener('dragleave', (event) => { if (state.view === 'import' && !event.relatedTarget) $('#drop-zone')?.classList.remove('drag-over'); });
    document.addEventListener('drop', async (event) => {
      if (state.view !== 'import') return;
      event.preventDefault();
      $('#drop-zone')?.classList.remove('drag-over');
      await importDroppedFiles(Array.from(event.dataTransfer?.files || []));
    });
    for (const id of ['image-folder','image-files']) $(`#${id}`).addEventListener('change', (event) => { if (event.target.files.length) bindImageFiles(event.target.files); event.target.value = ''; });

    document.addEventListener('keydown', (event) => {
      if (state.view === 'mapping' && !QC_MODE && event.key === 'Enter' && !event.isComposing && !event.ctrlKey && !event.metaKey && !event.altKey) {
        const origin = event.target instanceof Element ? event.target : document.body;
        if (!origin.closest('input, select, textarea, button')) { event.preventDefault(); confirmMapping(true); return; }
      }
      if (state.view === 'list' && !event.isComposing && !event.ctrlKey && !event.metaKey && !event.altKey) {
        const origin = event.target instanceof Element ? event.target : document.body;
        if (origin.closest('input, select, textarea')) return;
        const rows = [...document.querySelectorAll('#list-view .task-row')];
        if (!rows.length) return;
        const k = event.key.toLowerCase();
        if (k === 'arrowdown' || k === 'j') { event.preventDefault(); state.listIndex = Math.min(rows.length - 1, state.listIndex + 1); paintListFocus(); return; }
        if (k === 'arrowup' || k === 'k') { event.preventDefault(); state.listIndex = Math.max(0, state.listIndex - 1); paintListFocus(); return; }
        if (event.key === 'Enter') { event.preventDefault(); const row = rows[state.listIndex]; if (row) openRow(Number(row.dataset.row)); return; }
      }
      if (state.view !== 'work' || event.isComposing || event.defaultPrevented || $('dialog[open], .popup:popover-open')) return;
      const key = event.key.toLowerCase();
      if ((event.ctrlKey || event.metaKey) && ['enter','s'].includes(key) && $('#drawer').hidden) {
        event.preventDefault();
        if (!event.repeat) (key === 'enter' ? saveAndAdvance : qc ? qc.saveOnly : completeRow)();
        return;
      }
      if ((event.ctrlKey || event.metaKey) && (key === 'z' || key === 'y')) {
        event.preventDefault();
        if (!event.repeat) (key === 'y' || event.shiftKey ? redoStep : undoStep)();
        return;
      }
      if (event.altKey && !event.ctrlKey && !event.metaKey && key === 'f' && !event.repeat) {
        event.preventDefault();
        toggleRowFlag();
        return;
      }
      if (event.target.closest('input,textarea,select,[contenteditable],#drawer') || event.ctrlKey || event.metaKey || event.altKey) return;
      if (typeIndex() === 3) {
        if (/^[1-9]$/.test(event.key)) {
          const ref = rowImages()[Number(event.key) - 1];
          if (ref) { event.preventDefault(); toggleRanking(ref); return; }
        }
        if (/^[a-z]$/.test(key) && !['f','n','v'].includes(key)) {
          const ref = refOfLetter(key.toUpperCase());
          if (ref && rowImages().includes(ref)) { event.preventDefault(); toggleRanking(ref); return; }
        }
        if (event.key === 'Backspace') {
          const order = rankingOrder();
          if (order.length) {
            event.preventDefault();
            const ref = refOfLetter(order[order.length - 1]);
            if (ref) toggleRanking(ref);
            return;
          }
        }
      }
      if (key === 'r' && !event.repeat) { event.preventDefault(); if (!$('#drawer').hidden && state.drawer === 'rules') $('#drawer').hidden = true; else showDrawer('rules'); return; }
      if (/^[1-5]$/.test(event.key) && [0,1].includes(typeIndex())) { event.preventDefault(); setScore(MAIN_FIELD[typeIndex()], Number(event.key)); return; }
      if (event.key === 'ArrowLeft' || event.key === 'ArrowRight') { event.preventDefault(); stepImage(event.key === 'ArrowLeft' ? -1 : 1); return; }
      if (key === 'v' || (key === 'c' && typeIndex() !== 3)) { event.preventDefault(); state.mode = state.mode === 'single' ? 'compare' : 'single'; renderImageView(); renderEditor(); return; }
      if (key === 'n' && !event.repeat) { event.preventDefault(); openNewDialog(); return; }
      if (key === '[') { event.preventDefault(); switchAnnotation(-1); return; }
      if (key === ']') { event.preventDefault(); switchAnnotation(1); return; }
      if (event.key === '?') { event.preventDefault(); const guide = $('#shortcut-guide'); if (guide?.togglePopover) guide.togglePopover(); else openGuide(); }
    });

    window.addEventListener('pagehide', () => { if (state.saveTimer) saveDraft(); });
    window.addEventListener('hashchange', () => { if (location.hash === '#import') { showView('import'); renderImport(); } });
    setupSplit();
    setupStageResize();
  }

  const isPublishedResultsRoute = () => !QC_MODE &&
    new URLSearchParams(location.search).get('sample') === 'completed';

  async function openReviewRoute() {
    if (isPublishedResultsRoute() && location.hash === '#tasks') {
      await loadDemo({ silent:true, restoreWork:true, publishedResults:true });
      return;
    }
    const route = location.hash.slice(1);
    const routes = { demo:'mapping', tasks:'list', consistency:2, quality:3, ranking:5, caption:4, preview:'preview' };
    if (!Object.hasOwn(routes, route)) return;
    await loadDemo();
    if (!state.workbook) return;
    if (typeof routes[route] === 'number') { confirmMapping(false); openRow(routes[route], { saved:true }); }
    else if (route !== 'demo') { confirmMapping(false); showView(routes[route]); if (route === 'tasks') renderList(); if (route === 'preview') renderPreview(); }
  }

  const QC_ROLES = ['qcResult','qcNote','qcBy'];
  function addQcColumns() {
    const sheet = dataSheet(); const X = window.FramewordsXlsx;
    const missing = QC_ROLES.filter(role=>!state.config.fields[role]);
    if (!missing.length) return [];
    if (sheet.protected) { toast('数据工作表受保护，无法新增质检列。'); return []; }
    let last = X.lastMappedColumn(sheet, state);
    const added = missing.map(role=>{
      const column = X.colName(++last); const address = `${column}${state.config.header}`;
      state.patches[patchKey(sheet,address)] = { sheet:state.config.sheet, path:sheet.path, address, value:LABELS[role], type:'inlineStr', original:'', role, label:'新增质检列表头' };
      state.config.fields[role] = column;
      return { role, column, label:LABELS[role] };
    });
    saveDraft();
    return added;
  }
  // 把判定写入质检列（已映射的才写）；不改变“已保存 / 已完成”状态。
  function writeQcCells(row,values) {
    const sheet = dataSheet();
    for (const role of QC_ROLES) {
      const column = state.config.fields[role];
      if (!column || values[role] === undefined) continue;
      const address = `${column}${row}`; const value = String(values[role] ?? '');
      const record = addedRecord(row);
      if (record) { record.cells[column] = { value, type:'inlineStr' }; continue; }
      if (cellReadOnly(address)) continue;
      const original = String(sheet.cells.get(address)?.value ?? ''); const key = patchKey(sheet,address);
      if (value === original) delete state.patches[key];
      else state.patches[key] = { sheet:state.config.sheet, path:sheet.path, address, value, type:'inlineStr', original, role };
    }
  }
  const qcCells = (row) => Object.fromEntries(QC_ROLES.map(role=>[role,String(valueOf(role,row) || '')]));
  const qcColumns = () => QC_ROLES.filter(role=>state.config.fields[role]).map(role=>({ role, column:state.config.fields[role], label:LABELS[role] }));

  // ---------------------------------------------------------------- 质检接入（仅 ?mode=qc 时启用）
  const qcRowPatches = (row) => Object.values(state.patches).filter(patch=>patch.path === dataSheet().path && Number(patch.address.match(/\d+$/)[0]) === Number(row) && patch.role !== 'status' && !QC_ROLES.includes(patch.role));
  qc = window.FramewordsQC?.init({
    kind:'t2i', groupNoun:'提示词', typeNames:TYPE_NAMES, toast,
    hash:() => state.workbook.hash, sheetName:() => state.config.sheet, fileName:() => state.workbook.fileName,
    taskRows, typeOf, validate:(row) => validateRow(row),
    isAnnotated:(row) => !!state.completed[rowKey(row)] || valueOf('status',row) === '已标注',
    groupLabel:(row) => `${valueOf('id',row) || '提示词'} · ${String(valueOf('prompt',row)).slice(0,24)}`,
    // 实时质检时只把质检员改过的单元格算作质检修改；判定后任何一方再改动都会要求重新确认。
    rowSignature:(row) => JSON.stringify([qcRowPatches(row).map(patch=>[patch.address,patch.value]),addedRecord(row) ? Object.entries(addedRecord(row).cells).filter(([column])=>!QC_ROLES.some(role=>state.config.fields[role] === column)) : null]),
    addQcColumns, writeQcCells, qcColumns,
    rowChanges:(row) => qcRowPatches(row).filter(patch=>!live || live.editedByQc(patchKey(dataSheet(),patch.address))).map(patch=>({role:patch.role,label:LABELS[patch.role] || patch.address,address:patch.address,original:patch.original,value:patch.value})),
    revertRow:(row) => { for (const patch of qcRowPatches(row)) delete state.patches[patchKey(dataSheet(),patch.address)]; saveDraft(); },
    statusPatch:(row,value) => { const address = fieldAddress('status',row); return address && !cellReadOnly(address) ? {path:dataSheet().path,address,value,type:'inlineStr'} : null; },
    openRow:(row) => openRow(row,{saved:true}), currentRow:() => state.row, showView, saveDraft, buildExportParts,
    loadWorkbook:(bytes,fileName,base) => loadWorkbook(bytes,fileName,base), confirmMapping, hasWorkbook:() => !!state.workbook,
    refreshHeader:renderWorkHeader,
    rerender:() => { renderWorkHeader(); renderEditor(); renderMedia(); updateStatus(); }
  }) || null;

  setupEvents();
  if (QC_MODE || location.hash === '#import') { showView('import'); renderImport(); }
  openReviewRoute();
  if (new URLSearchParams(location.search).get('handoff') === '1') {
    window.FramewordsHandoff?.consumePendingWorkbook().then((item) => {
      if (item?.bytes) {
        history.replaceState(null, '', location.pathname);
        loadWorkbook(new Uint8Array(item.bytes), item.fileName, '', { media:item.media, startMedia:!!item.media?.length });
      } else { showView('import'); renderImport(); toast('首页文件交接失败，请在这里重新选择文件。'); }
    });
  } else if (!QC_MODE && !location.hash) {
    (async () => {
      const resume = new URLSearchParams(location.search).get('resume');
      const saved = await window.FramewordsIO?.loadActiveWorkbook('t2i', resume);
      if (state.workbook) return;
      if (resume && !saved?.bytes) {
        showView('import'); renderImport();
        toast('原工作簿不在本机缓存中，请选择原文件恢复草稿。');
        return;
      }
      if (saved?.bytes) {
        await loadWorkbook(new Uint8Array(saved.bytes), saved.fileName, '', { silent:true, restoreWork:true, expectedHash:resume, media:saved.media, fromCache:true });
      } else {
        await loadDemo({ silent:true, restoreWork:true, publishedResults:true });
      }
    })();
  }

  // ---------------------------------------------------------------- 实时同步接入（标注端共享进度；质检端 ?mode=qc&live=会话 实时质检）
  live = window.FramewordsLive?.attach({
    kind:'t2i', isQc:QC_MODE, state, groupDoneKey:'groupCompleted', groupNoun:'提示词', toast, labels:LABELS, qcRoles:QC_ROLES, qcCells,
    view:() => state.view, hasWorkbook:() => !!state.workbook, currentRow:() => state.row, taskRows,
    rowLabel:(row) => String(valueOf('id',row) || ''),
    progress:() => ({ done:taskRows().filter(row=>state.completed[rowKey(row)]).length, total:taskRows().length }),
    openRow:(row) => openRow(row,{saved:true}), showList, saveDraft, confirmMapping, loadWorkbook:(bytes,fileName,base) => loadWorkbook(bytes,fileName,base),
    refreshHeader:() => { if (state.view === 'work' && state.row) renderWorkHeader(); },
    refresh:() => {
      if (state.view === 'work' && state.row) { renderWorkHeader(); renderEditor(); renderMedia(); updateStatus(); }
      else if (state.view === 'list') showList();
      else if (state.view === 'mapping') renderMapping();
    }
  }) || null;
})();
