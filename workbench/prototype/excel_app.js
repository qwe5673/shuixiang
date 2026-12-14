(() => {
  'use strict';
  const SAMPLE_BASE64 = window.VideoPortfolioSample.data;
  const QC_MODE = !!window.FramewordsQC?.isQcMode();
  const liveSession = new URLSearchParams(location.search).get('live');
  const DRAFT_KEY = QC_MODE && liveSession ? 'jianji-live-draft-' + liveSession : QC_MODE ? 'framewords-excel-draft-qc-v1' : 'framewords-excel-draft-v2';
  let qc = null, live = null;
  const SAMPLE_SHA256 = window.VideoPortfolioSample.sha256;
  const PREF_KEY = 'framewords-excel-layout-v2';
  const XML_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const LABELS = { qcResult:'质检结果', qcNote:'质检意见', qcBy:'质检员', id:'编号', video:'视频', type:'任务类型', description:'描述', question:'问题', answer:'标准答案', eventName:'事件名称', eventDescription:'事件描述', category:'分类', start:'开始时间(秒)', end:'结束时间(秒)', tags:'问题标签', source:'信息来源', answerability:'可回答性', status:'标注状态', rule:'规则说明', scope:'描述范围' };
  const TYPE_NAMES = ['视频描述','视频问答','事件时间段'];
  const ANSWERABILITY = ['有充分依据','只能部分回答','视频未提供相关信息','问题含糊或前提错误'];
  const ALIASES = { qcResult:['质检判定'], qcNote:['质检备注'], qcBy:['质检人'], video:['视频链接','视频路径','video','video_url'], answer:['答案','标准回答'], start:['开始时间','起点','start'], end:['结束时间','终点','end'], description:['视频描述','标准描述'], id:['任务编号','id'], tags:['标签','问题标签','分类标签','缺陷标签','错误类型'] };
  const $ = (selector) => document.querySelector(selector);
  const escapeHtml = (value) => String(value ?? '').replace(/[&<>"']/g, (char) => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[char]));
  const escapeXml = (value) => String(value ?? '').replace(/[&<>]/g, (char) => ({'&':'&amp;','<':'&lt;','>':'&gt;'}[char]));
  const nodes = (root, name) => Array.from(root.getElementsByTagNameNS('*', name));
  const textOf = (root, name) => nodes(root, name).map((node) => node.textContent).join('');
  const formatTime = (ms) => `${String(Math.floor(ms / 60000)).padStart(2,'0')}:${(ms / 1000 % 60).toFixed(2).padStart(5,'0')}`;
  const sourcePath = (base, target) => decodeURIComponent(new URL(target, `https://workbook.local/${base}`).pathname.slice(1));
  const relationsPath = (path) => path.replace(/([^/]+)$/, '_rels/$1.rels');
  const columnNumber = (column) => [...column].reduce((sum, char) => sum * 26 + char.charCodeAt(0) - 64, 0);
  const state = { workbook:null, config:null, patches:{}, completed:{}, addedRows:[], deletedRows:[], videoCompleted:{}, row:null, filter:'全部', mappingMode:'issues', queueMode:'table', storyboardPage:0, storyboardLoad:null, checkedRows:{}, videoDurations:new Map(), duration:0, loop:false, errors:[], urls:new Map(), bindings:{}, videoFolder:new Map(), videoFolderPaths:new Map(), unlockedQuestion:{}, saveTimer:null, toastTimer:null, view:'import', drawer:null, focusedField:null, trackLayouts:{}, timelineHeight:228, restoreImportedStatus:false, mediaLoad:null, zoom:1, selected:new Set(), undo:[], redo:[], undoLock:false, frames:new Map(), frameToken:0, frameBuiltFor:null, frameIndex:-1, listRows:[], listIndex:0, termEdits:{}, customTags:[], mappingPreview:'' };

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
    return { path, xml, doc, cells, rows:nodes(doc,'row').map((node) => Number(node.getAttribute('r'))), populatedRows:new Set([...cells].filter(([,cell]) => String(cell.value).trim()).map(([address]) => Number(address.match(/\d+/)[0]))), merges:nodes(doc,'mergeCell').map((node) => node.getAttribute('ref')), protected:nodes(doc,'sheetProtection').length > 0 };
  }

  async function decodeWorkbook(bytes, fileName, isDemo) {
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
    return { fileName, bytes, parts, sheets, hash, isDemo:isDemo || hash === SAMPLE_SHA256, media:Object.keys(parts).filter((name) => /\.(mp4|webm|ogv|ogg|mov)$/i.test(name)), ole:Object.keys(parts).filter((name) => /^xl\/embeddings\/.*\.bin$/i.test(name)) };
  }

  function toast(message, options = {}) {
    $('#toast').textContent = message; $('#toast').hidden = false;
    $('#toast').classList.toggle('export-guidance',!!options.guidance);
    $('#toast').dataset.duration = String(options.duration || 5000);
    clearTimeout(state.toastTimer); state.toastTimer = setTimeout(() => { $('#toast').hidden = true; },options.duration || 5000);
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
      window.FramewordsIO.saveDraft(DRAFT_KEY, { demo:state.workbook.isDemo, hash:state.workbook.hash, fileName:state.workbook.fileName, config:state.config, patches:state.patches, completed:state.completed, addedRows:state.addedRows, deletedRows:state.deletedRows, videoCompleted:state.videoCompleted, checkedRows:state.checkedRows, termEdits:state.termEdits, deletedTags:state.deletedTags, customTags:state.customTags });
      $('#draft-status').textContent = `已存草稿 · 改 ${Object.keys(state.patches).length}${state.addedRows.length ? ` · 增 ${state.addedRows.length}` : ''}`;
      live?.changed();
      $('#draft-status').dataset.state = 'saved'; updateRecordSaveStatus(); return true;
    } catch (error) {
      $('#draft-status').textContent = '⚠ 本机草稿保存失败，请立即导出并保持页面打开';
      $('#draft-status').dataset.state = 'error'; updateRecordSaveStatus(); toast(`保存失败：${error.message}`); return false;
    }
  }

  function scheduleSave() {
    delete $('#draft-status').dataset.state;
    $('#draft-status').textContent = '修改已记录，正在保存草稿…';
    $('#draft-status').dataset.state = 'pending';
    updateRecordSaveStatus();
    clearTimeout(state.saveTimer); state.saveTimer = setTimeout(saveDraft,500);
  }

  function showView(view) {
    $('#tag-system-menu').hidden = true;
    const changed = state.view !== view;
    if (state.view === 'list' && view !== 'list') state.storyboardLoad?.abort();
    state.view = view;
    document.body.classList.toggle('work-mode',view === 'work');
    const action = {mapping:'import'}[view] || view;
    document.querySelectorAll('.workflow-nav button').forEach(button => {
      if (button.dataset.action === action) button.setAttribute('aria-current','page');
      else button.removeAttribute('aria-current');
    });
    document.querySelectorAll('.popup:popover-open').forEach(panel => panel.hidePopover());
    for (const name of ['import','mapping','list','work','preview']) $(`#${name}-view`).hidden = name !== view;
    $('#drawer').hidden = true; $('#video').pause();
    if (view !== 'work') state.loop = false;
    if (changed) window.scrollTo(0,0);
  }

  function renderImport() {
    const draft = readSavedDraft();
    $('#import-view').innerHTML = `
      <div class="import-shell">
        ${draft ? `<div class="new-draft-note"><div><strong>存在本机草稿：${escapeHtml(draft.fileName)}</strong><p class="muted">重新选择同一原文件即可自动恢复全部标注进度</p></div><button class="accent-outline tiny" data-action="choose-file">选择原文件恢复</button></div>` : ''}
        <section class="import-stage" id="drop-zone">
          <div class="import-intro">
            <span class="import-eyebrow">VIDEO ANNOTATION</span>
            <h1>视频标注工作台</h1>
            <p>${QC_MODE ? '选择需要质检的 Excel 结果表。' : '拖入视频即可开始标注，也可导入任务表后绑定对应视频。'}</p>
            <div class="import-actions">
              <button class="primary" data-action="choose-file">选择 Excel 工作簿</button>
              ${QC_MODE ? '' : '<button class="primary" data-action="choose-media">导入视频素材</button>'}
              <button data-action="demo">打开示例数据体验</button>
            </div>
          </div>
        </section>
        <section class="import-support" aria-label="快捷入口">
          <h2>${QC_MODE ? '可拖入 Excel 结果表' : '可拖入视频或任务表'}</h2>
          <a href="samples/portfolio_cases/视频标注示例.xlsx" download>下载示例表</a>
          <a href="samples/portfolio_cases/guide.html#video">试标指南</a>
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
      const loaded = IO ? await IO.fileToWorkbookBytes('video', file) : { bytes: new Uint8Array(await file.arrayBuffer()), fileName: file.name };
      await loadWorkbook(loaded.bytes, loaded.fileName, false);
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
      const task = IO.mediaToWorkbook('video', files);
      await loadWorkbook(task.bytes, task.fileName, false, { media:task.media, startMedia:true });
    } catch (error) { toast(`导入失败：${error.message}`); }
  }

  async function loadWorkbook(bytes, fileName, isDemo = false, opts = {}) {
    if (state.workbook && !opts.silent && !state.workbook.isDemo && !confirm('打开其他工作簿？当前标注会保存在本机草稿中。')) return;
    if (state.workbook && (state.saveTimer || $('#draft-status').dataset.state === 'error') && !saveDraft()) return;
    delete $('#draft-status').dataset.state;
    $('#draft-status').textContent = '正在读取工作簿…';
    try {
      const workbook = await decodeWorkbook(bytes,fileName,isDemo);
      const media = opts.media || [];
      workbook.localMedia = new Map(media.map(({ref, file}) => [ref, file]));
      if (state.saveTimer && !saveDraft()) return;
      if (opts.expectedHash && workbook.hash !== opts.expectedHash) {
        showView('import'); renderImport();
        toast('缓存的工作簿与草稿不匹配，请选择原文件恢复。');
        return;
      }
      for (const [key, url] of state.urls) { if (!key.startsWith('folder:')) URL.revokeObjectURL(url); }
      for (const key of [...state.urls.keys()]) { if (!key.startsWith('folder:')) state.urls.delete(key); }
      state.bindings = {}; state.videoDurations.clear(); state.mediaLoad = null; state.termEdits = {}; state.deletedTags = []; state.customTags = []; state.mappingPreview = ''; state.unlockedQuestion = {};
      state.workbook = workbook; state.patches = {}; state.completed = {}; state.addedRows = []; state.deletedRows = []; state.videoCompleted = {}; state.checkedRows = {}; state.filter = '全部'; state.listQuery = ''; state.mappingMode = 'issues'; state.storyboardPage = 0; state.row = null; state.restoreImportedStatus = true;
      state.config = { sheet:workbook.sheets[0].name, header:1, defaultType:TYPE_NAMES[0], fields:{}, rules:workbook.sheets.find((sheet) => /规则/.test(sheet.name))?.name || '', tags:workbook.sheets.find((sheet) => /标签/.test(sheet.name))?.name || '', index:workbook.sheets.find((sheet) => /索引|词条/.test(sheet.name))?.name || '' };
      const draft = readSavedDraft(workbook.hash);
      if (draft?.hash === workbook.hash) { state.restoreImportedStatus = false; state.config = draft.config; state.patches = draft.patches; state.completed = draft.completed; state.addedRows = draft.addedRows || []; state.deletedRows = draft.deletedRows || []; state.videoCompleted = draft.videoCompleted || {}; state.checkedRows = draft.checkedRows || {}; state.termEdits = draft.termEdits || {}; state.deletedTags = draft.deletedTags || []; state.customTags = draft.customTags || []; if (!opts.silent) toast('已匹配同一原文件并恢复草稿。'); }
      else autoMapFields();
      if (!isDemo && !QC_MODE && !opts.fromCache) {
        window.FramewordsIO.saveActiveWorkbook('video', bytes, fileName, workbook.hash, media).then(saved => {
          if (!saved && media.length && state.workbook === workbook) toast('视频已载入，但本机空间不足或无法缓存。请保留页面并及时导出。');
        });
      }
      $('#list-nav').disabled = false; $('#export-nav').disabled = false;
      if ($('#work-nav')) $('#work-nav').disabled = false;
      $('#draft-status').textContent = isDemo && !opts.publishedResults ? '示例体验中 · 点顶栏「导入」载入正式文件' : `已载入 ${fileName}`;
      const rows = taskRows();
      if (opts.startMedia && rows.length) {
        confirmMapping(true);
        return;
      }
      if (opts.restoreWork && !QC_MODE && rows.length) {
        if (state.restoreImportedStatus) { restoreImportedCompletion(); state.restoreImportedStatus = false; }
        saveDraft();
        const resume = opts.expectedHash && readResume();
        const row = resume?.row || rows.find(item => !state.completed[rowKey(item)]) || rows[0];
        if (opts.expectedHash) openRow(row,{saved:true, at:resume?.time ?? null});
        else showList();
        return;
      }
      if (!QC_MODE && !location.hash && rows.length && mappingDiagnostics(rows).issues.size === 0) {
        confirmMapping(false);
        if (!opts.silent) toast('字段已自动匹配，已进入任务清单（点「导入 → 调整列映射」可核对列）');
      } else {
        showView('mapping'); renderMapping();
      }
    } catch (error) { toast(`无法导入：${error.message}`); $('#draft-status').textContent = '导入失败，请检查文件格式'; }
  }

  const dataSheet = () => state.workbook.sheets.find((sheet) => sheet.name === state.config.sheet);
  const patchKey = (sheet, address) => `${sheet.path}!${address}`;
  const cellValue = (sheet,address) => state.patches[patchKey(sheet,address)]?.value ?? state.addedRows.find(record => record.path === sheet.path && record.row === Number(address.match(/\d+/)[0]))?.cells[address.match(/[A-Z]+/)[0]]?.value ?? sheet.cells.get(address)?.value ?? '';
  const fieldAddress = (role,row = state.row) => state.config.fields[role] ? `${state.config.fields[role]}${row}` : '';
  const valueOf = (role,row = state.row) => fieldAddress(role,row) ? cellValue(dataSheet(),fieldAddress(role,row)) : '';
  const typeOf = (row) => TYPE_NAMES.includes(valueOf('type',row)) ? valueOf('type',row) : state.config.defaultType;
  const originalRows = () => dataSheet().rows.filter((row) => row > state.config.header && dataSheet().populatedRows.has(row));
  const taskRows = () => [...originalRows().filter(row=>!state.deletedRows.some(record=>record.path===dataSheet().path && record.row===row)), ...state.addedRows.filter(record => record.path === dataSheet().path).map(record => record.row)];
  const rowKey = (row = state.row) => `${dataSheet().path}!${row}`;
  const addedRecord = (row = state.row) => state.addedRows.find(record => record.path === dataSheet().path && record.row === row);
  const videoKey = (row = state.row) => `${dataSheet().path}|${videoReference(row) || (valueOf('id',row) ? `id:${valueOf('id',row)}` : addedRecord(row)?.videoIdentity || `row:${row}`)}`;
  const videoRows = (row = state.row) => taskRows().filter(candidate => videoKey(candidate) === videoKey(row));
  const videoTasks = () => {
    const videos = new Map();
    for (const row of taskRows()) if (!videos.has(videoKey(row))) videos.set(videoKey(row),row);
    return [...videos.values()];
  };
  const descriptionScope = (row = state.row) => valueOf('scope',row) || addedRecord(row)?.scope || (valueOf('start',row) === '' && valueOf('end',row) === '' ? '整段':'分段');

  function headerColumns() {
    return [...dataSheet().cells].filter(([address]) => Number(address.match(/\d+/)[0]) === state.config.header).map(([address,cell]) => ({ column:address.match(/[A-Z]+/)[0], label:cell.value })).sort((a,b) => columnNumber(a.column)-columnNumber(b.column));
  }

  function autoMapFields() {
    const columns = headerColumns();
    state.config.fields = Object.fromEntries(Object.entries(LABELS).map(([role,label]) => [role,columns.find((column) => [label,...(ALIASES[role] || [])].some((name) => String(name).toLowerCase() === String(column.label).trim().toLowerCase()))?.column || '']));
  }

  function mappingDiagnostics(rows) {
    const rolesAtColumn = new Map();
    const usedTypes = new Set(rows.map(row => typeOf(row)));
    const important = new Set(['id','video']);
    for (const [type,roles] of [
      [TYPE_NAMES[0],['description']],
      [TYPE_NAMES[1],['question','answer']],
      [TYPE_NAMES[2],['eventName','eventDescription','category','start','end']]
    ]) {
      if (usedTypes.has(type)) roles.forEach(role => important.add(role));
    }
    if (usedTypes.has(TYPE_NAMES[0]) && rows.some(row => typeOf(row) === TYPE_NAMES[0] && descriptionScope(row) === '分段')) {
      important.add('start'); important.add('end');
    }
    Object.keys(LABELS).forEach(role => {
      const column = state.config.fields[role];
      if (column) rolesAtColumn.set(column,[...(rolesAtColumn.get(column) || []),role]);
    });
    const issues = new Map();
    for (const [role,label] of Object.entries(LABELS)) {
      const column = state.config.fields[role];
      const peers = rolesAtColumn.get(column) || [];
      if (peers.length > 1) issues.set(role,`${column} 列同时分配给 ${peers.filter(item => item !== role).map(item => LABELS[item]).join('、')}`);
      else if (!column && important.has(role)) issues.set(role,`${label}尚未匹配`);
    }
    return {rolesAtColumn,issues};
  }

  function renderMapping(focusSelector) {
    const sheets = state.workbook.sheets.map(sheet => sheet.name);
    const sheetOptions = (selected, optional = false) => `${optional ? '<option value="">不使用</option>' : ''}${sheets.map(name => `<option ${name === selected ? 'selected' : ''}>${escapeHtml(name)}</option>`).join('')}`;
    const columns = headerColumns();
    const rows = taskRows();
    const {rolesAtColumn,issues} = mappingDiagnostics(rows);
    const fields = Object.entries(LABELS);
    const types = new Set(rows.map(typeOf));
    const required = ['id','video'];
    if (types.has(TYPE_NAMES[0])) required.push('description');
    if (types.has(TYPE_NAMES[1])) required.push('question','answer','answerability');
    if (types.has(TYPE_NAMES[2])) required.push('eventName','eventDescription','category');
    const mappedRequired = required.filter(role => state.config.fields[role]).length;
    const sampleRow = rows[0] ?? state.config.header + 1;
    const cards = columns.map(column => {
      const hits = rolesAtColumn.get(column.column) || [];
      const status = hits.length > 1 ? 'conflict' : hits.length ? 'mapped' : 'unused';
      const raw = rows.slice(0,50).map(row => String(cellValue(dataSheet(),`${column.column}${row}`) || '').trim());
      const distinct = [...new Set(raw.filter(Boolean))];
      const sample = distinct.slice(0,3).join(' / ');
      const filled = raw.filter(Boolean).length;
      const more = distinct.length > 3 ? ` 等 ${distinct.length} 种` : '';
      const isRequired = hits.some(role => required.includes(role));
      return `<article class="col-card" data-status="${status}">
        <header><b>${column.column}</b><span>${escapeHtml(column.label || '空表头')}</span>${isRequired ? '<em>必填</em>' : ''}</header>
        <p class="col-sample" title="本列共 ${filled} 行有内容，${distinct.length} 种不同取值；这里显示前 3 种"><i>样例</i>${sample ? escapeHtml(sample + more) : '空'}</p>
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
    const previewRoles = ['id','video','type','description','question','answer','answerability','eventName','eventDescription','category','tags','source','start','end'].filter(role => state.config.fields[role]);
    const previewRows = rows.slice(0,5);
    const activePreview = state.mappingPreview && state.workbook.sheets.some(s => s.name === state.mappingPreview) ? state.mappingPreview : '';
    let preview = '';
    if (activePreview) {
      const targetSheet = state.workbook.sheets.find(s => s.name === activePreview);
      const colNames = [...new Set([...targetSheet.cells.keys()].map(addr => addr.match(/[A-Z]+/)[0]))].sort((a,b) => columnNumber(a)-columnNumber(b));
      preview = targetSheet.rows.length ? `<table class="preview-table"><thead><tr><th scope="col">行</th>${colNames.map(c => `<th scope="col">${c}</th>`).join('')}</tr></thead><tbody>${targetSheet.rows.slice(0,30).map(r => `<tr><th scope="row">${r}</th>${colNames.map(c => { const val = escapeHtml(cellValue(targetSheet,`${c}${r}`)); return `<td title="${val}">${val || '<i>—</i>'}</td>`; }).join('')}</tr>`).join('')}</tbody></table>` : '<p class="mapping-message">该工作表为空。</p>';
    } else {
      preview = previewRoles.length && previewRows.length
        ? `<table class="preview-table"><thead><tr><th scope="col">行</th>${previewRoles.map(role => `<th scope="col">${LABELS[role]}</th>`).join('')}</tr></thead><tbody>${previewRows.map(row => `<tr><th scope="row">${row}</th>${previewRoles.map(role => `<td title="${escapeHtml(valueOf(role,row))}">${escapeHtml(valueOf(role,row)) || '<i>—</i>'}</td>`).join('')}</tr>`).join('')}</tbody></table>`
        : '<p class="mapping-message">还没有映射任何字段。</p>';
    }
    $('#mapping-view').innerHTML = `
      <header class="preflight-header">
        <div>
          <h1>工作簿预检</h1>
          <p class="muted">${escapeHtml(state.workbook.fileName)} · ${escapeHtml(state.config.sheet)} · ${rows.length} 行 × ${columns.length} 列 · <b>${mappedRequired}/${required.length}</b> 必填已映射</p>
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
            ${rows.length ? '' : '<p class="mapping-message warning">表头之后没有数据，请核对工作表和表头行。</p>'}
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
          </section>
          ${dropdownSummaryMarkup()}
          <section class="side-card">
            <header><h2>工作簿体检</h2></header>
            <ul class="facts">
              <li><span>工作表</span><b>${state.workbook.sheets.length}</b></li>
              <li><span>内嵌媒体</span><b>${state.workbook.media.length}</b></li>
              <li><span>OLE 对象</span><b>${state.workbook.ole.length}</b></li>
              <li><span>合并区域</span><b>${dataSheet().merges.length}</b></li>
              <li><span>工作表保护</span><b>${dataSheet().protected ? '是' : '否'}</b></li>
            </ul>
          </section>
        </aside>
      </div>`;

    if (focusSelector) ($(focusSelector) || $('[data-map-column]'))?.focus({preventScroll:true});
  }

  function rawTable(sheet,rows,columns,rolesAtColumn) {
    return `<div class="table-scroll" tabindex="0" role="region" aria-label="工作表前几行"><table class="raw-table">
      <thead><tr><th scope="col">行号</th>${columns.map(({column,label}) => {
        const roles = rolesAtColumn.get(column) || [];
        const status = roles.length > 1 ? 'conflict' : roles.length ? 'mapped' : 'unmapped';
        return `<th scope="col" data-match="${status}">${column}<span>${escapeHtml(label || '空表头')}</span><small>${roles.length ? roles.map(role => LABELS[role]).join(' / ') : '保留原列'}</small></th>`;
      }).join('')}</tr></thead>
      <tbody>${rows.map(row => `<tr><th scope="row">${row}</th>${columns.map(({column}) => {
        const value = escapeHtml(cellValue(sheet,`${column}${row}`));
        return `<td title="${value}">${value}</td>`;
      }).join('')}</tr>`).join('')}</tbody>
    </table></div>`;
  }

  function confirmMapping(start = false) {
    const rows = taskRows();
    const {rolesAtColumn} = mappingDiagnostics(rows);
    if ([...rolesAtColumn.values()].some(roles => roles.length > 1)) {
      state.mappingMode = 'issues';
      renderMapping('[data-map-mode="issues"]');
      window.FramewordsIssues.show({
        title:'请核对重复映射的列',
        items:[...rolesAtColumn].filter(([,roles]) => roles.length > 1).map(([column,roles]) => ({
          title:column+' 列', detail:roles.map(role => LABELS[role]).join('、'),
          locate:() => { state.mappingPreview = ''; renderMapping(); window.FramewordsIssues.flash(document.querySelector('[data-map-column="'+column+'"]')); }
        }))
      });
      return;
    }
    if (!rows.length) {
      $('#header-row').focus();
      toast('表头之后没有数据，请核对工作表和表头行。');
      return;
    }
    if (state.restoreImportedStatus) { restoreImportedCompletion(); state.restoreImportedStatus = false; }
    if (!saveDraft()) return;
    if (qc) { qc.afterMapping(); return; }
    if (start) openRow(rows.find(row => !state.completed[rowKey(row)]) ?? rows[0],{saved:true});
    else showList();
  }

  function restoreImportedCompletion() {
    for (const row of taskRows()) {
      if (valueOf('status',row) === '已标注' && validateRow(row).length === 0) {
        state.completed[rowKey(row)] = true;
      }
    }
  }

  function annotationTypeLabel(row) {
    return typeOf(row) === TYPE_NAMES[0] ? `${descriptionScope(row)}描述` : typeOf(row);
  }

  function rowTimeLabel(row) {
    const {start, end} = rowRange(row);
    if (start !== null && end !== null) return `${formatTime(start)}–${formatTime(end)}`;
    return typeOf(row) === TYPE_NAMES[0] && descriptionScope(row) === '整段' ? '整段' : '待设置';
  }

  function videoRowSummary(row) {
    const type = typeOf(row);
    if (type === TYPE_NAMES[1]) {
      const q = valueOf('question', row);
      const a = valueOf('answer', row);
      if (!q && !a) return '';
      return `${q ? `问：${q}` : ''}${a ? ` ｜ 答：${a}` : ''}`;
    }
    if (type === TYPE_NAMES[2]) {
      const ev = valueOf('eventName', row);
      const desc = valueOf('description', row);
      return [ev, desc].filter(Boolean).join(' · ');
    }
    return valueOf('description', row);
  }

  function renderList() {
    state.storyboardLoad?.abort();
    const groups = new Map();
    const sheetPath = dataSheet().path;
    const edited = new Set(Object.values(state.patches)
      .filter(patch => patch.path === sheetPath && patch.role !== 'status')
      .map(patch => Number(patch.address.match(/\d+$/)[0])));
    const counts = {'待标':0, '存疑':0, '已保存':0, '待修复':0};
    const flags = window.FramewordsIO.readFlags(state.workbook.hash);
    for (const row of taskRows()) {
      const key = videoKey(row);
      if (!groups.has(key)) {
        const source = videoReference(row);
        groups.set(key, {key, name:BUNDLED_MEDIA.find(item => item.source === source)?.title || source.split(/[\\/]/).pop() || '待绑定视频', source, id:valueOf('id',row), rows:[], saved:0, done:!!state.videoCompleted[key]});
      }
      const group = groups.get(key);
      const saved = !!state.completed[rowKey(row)];
      const flag = flags[rowKey(row)];
      const flagged = !!flag;
      const rejected = !saved && valueOf('status',row) === '质检驳回';
      const needsCheck = saved || state.checkedRows[rowKey(row)] || edited.has(row) || valueOf('status',row) === '已标注';
      const issue = needsCheck ? validateRow(row)[0] : rejected ? { message:'质检驳回，请按质检意见修正后保存' } : null;
      const status = flagged ? '存疑' : (rejected || issue) ? '待修复' : saved ? '已保存' : '待标';
      if (status === '已保存') group.saved++;
      const reason = flag?.reason || '';
      group.rows.push({row, status, issue, rejected, flagged, reason});
      counts[status]++;
    }
    const total = counts['待标'] + counts['存疑'] + counts['已保存'] + counts['待修复'];
    const pct = total ? Math.round((counts['已保存'] / total) * 100) : 0;
    const visibleGroups = [];
    const query = (state.listQuery || '').trim().toLowerCase();
    for (const group of groups.values()) {
      const matching = group.rows.filter(item => {
        if (state.filter !== '全部' && item.status !== state.filter) return false;
        if (!query) return true;
        if (/^#\d+$/.test(query)) return Number(query.slice(1)) === item.row;
        if (/^\d+$/.test(query) && Number(query) === item.row) return true;
        const fields = ['id','question','answer','description','eventName','eventDescription'];
        return [group.name, group.source, ...fields.map(role => valueOf(role,item.row))]
          .some(value => String(value).toLowerCase().includes(query));
      });
      if (matching.length) visibleGroups.push({...group, matching});
    }
    const statusTag = (status, rejected = false) => rejected ? '<span class="status-tag rejected">质检驳回</span>' : status === '存疑' ? '<span class="status-tag flagged">⚑ 存疑</span>' : `<span class="status-tag ${status === '已保存' ? 'done' : status === '待修复' ? 'issue' : ''}">${status}</span>`;
    const videoTone = (row) => typeOf(row) === TYPE_NAMES[1] ? 'qa' : typeOf(row) === TYPE_NAMES[2] ? 'event' : 'desc';
    const resumePoint = readResume();
    state.filteredRows = visibleGroups.flatMap(group => group.matching.map(item => item.row));
    const selectedCount = state.selected.size;
    const isStoryboard = state.queueMode === 'storyboard';
    const records = isStoryboard ? '' : visibleGroups.map(group => {
      const next = group.matching.find(item => item.status !== '已保存') || group.matching[0];
      const groupPct = group.rows.length ? Math.round((group.saved / group.rows.length) * 100) : 0;
      const typeCounts = [...new Set(group.rows.map(item => annotationTypeLabel(item.row)))].join(' · ');
      const poster = BUNDLED_MEDIA.find(item => item.source === group.source)?.poster
        || (/bunny/i.test(group.source) ? 'prototype/media/poster.jpg' : '');
      return `
      <section class="task-group video-task-card">
        <header class="video-card-hero">
          <button type="button" class="video-card-poster" data-row="${next.row}" title="点击进入视频标注：${escapeHtml(group.name)}">
            ${poster ? `<img class="poster-fallback-img" src="${escapeHtml(poster)}" alt="" onerror="this.hidden=true">` : ''}
            <span data-frame-label>${poster ? '' : '视频预览'}</span>
            <canvas width="320" height="180" data-frame-row="${next.row}" hidden></canvas>
            <i class="poster-play" aria-hidden="true">▶</i>
            ${group.id ? `<span class="poster-id">${escapeHtml(group.id)}</span>` : ''}
          </button>
          <div class="video-card-meta">
            <div class="video-card-title-row">
              <h2 title="${escapeHtml(group.source)}">${escapeHtml(group.name)}</h2>
              <div class="video-card-actions">
                <span class="meta-pill ${group.saved === group.rows.length ? 'done' : ''}">进度 ${group.saved}/${group.rows.length}</span>
                <span class="mini-meter" aria-hidden="true"><i style="width:${groupPct}%"></i></span>
                <button class="primary tiny" data-row="${next.row}" ${next.issue ? 'data-review-issue' : ''}>${group.saved === group.rows.length ? '查看标注 →' : '开始标注 →'}</button>
              </div>
            </div>
            <p class="video-card-sub">${escapeHtml(typeCounts || '视频任务')} · 共 ${group.rows.length} 条片段标注${group.source ? ` · 路径：${escapeHtml(group.source)}` : ''}</p>
          </div>
        </header>
        <div class="t2i-subtasks video-subtasks" role="list" aria-label="本视频标注片段">
          ${group.matching.map(({row,status,issue,rejected,reason}) => {
            const excerpt = videoRowSummary(row);
            const tags = splitTags(valueOf('tags', row)).slice(0, 3);
            const timeTxt = rowTimeLabel(row);
            return `<div class="task-row t2i-subtask-row video-subtask-row" role="listitem" data-row="${row}">
              <label class="pick" title="勾选批量操作"><input type="checkbox" data-pick="${row}" ${state.selected.has(row) ? 'checked' : ''} aria-label="选择第 ${row} 行"></label>
              <span class="subtask-row-no mono">#${row}${addedRecord(row) ? '+' : ''}</span>
              <span class="task-type-pill" data-tone="${videoTone(row)}">${escapeHtml(annotationTypeLabel(row))}</span>
              <span class="time-range-pill mono">${escapeHtml(timeTxt)}</span>
              <span class="subtask-summary">${excerpt ? `<b>${escapeHtml(excerpt)}</b>` : '<em class="faint-text">待填写描述或答案</em>'}${tags.map(t => `<i class="mini-tag">${escapeHtml(t)}</i>`).join('')}${issue ? `<small class="issue-inline">${escapeHtml(issue.message)}</small>` : ''}${reason ? `<small>${escapeHtml(reason)}</small>` : ''}</span>
              ${statusTag(status,rejected)}
              <button class="tiny ghost subtask-go" data-row="${row}" ${issue && !rejected ? 'data-review-issue' : ''}>标注 →</button>
            </div>`;
          }).join('')}
        </div>
      </section>`;
    }).join('');
    $('#list-view').innerHTML = `
      <header class="page-title list-hero">
        <div>
          <h1>视频标注任务清单</h1>
          <p class="muted">${escapeHtml(state.workbook.fileName)} · 共 <b>${groups.size}</b> 个视频 · 已完成 <b>${counts['已保存']}</b> / ${total} 条（${pct}%）</p>
        </div>
        <div class="page-title-actions">
          <button class="ghost" data-action="bind-video-folder" title="批量匹配本地视频目录">📂 绑定视频目录</button>
          ${resumePoint ? ('<button data-action="resume-last">回到上次 · #' + resumePoint.row + '</button>') : ''}
          <button class="mapping-button" data-action="mapping">列映射</button>
          <button class="primary" data-action="resume">${counts['已保存'] >= total && total ? '查看标注 →' : '开始标注 →'}</button>
        </div>
      </header>
      <div class="list-kpi-bar"><div class="list-kpi-fill" style="width:${pct}%"></div></div>
      <div class="task-list-top">
        <input id="task-search" type="search" aria-label="搜索视频标注" placeholder="视频编号、文件名、#Excel 行号或内容" value="${escapeHtml(state.listQuery || '')}">
        <div class="task-filters" aria-label="筛选标注">${['全部','待标','存疑','已保存','待修复'].map(status => `<button data-filter="${status}" aria-pressed="${state.filter === status}">${status} <em>${status === '全部' ? total : counts[status]}</em></button>`).join('')}</div>
        <span class="list-hint"><kbd>↑</kbd><kbd>↓</kbd> 选任务 · <kbd>Enter</kbd> 进入标注</span>
        <div class="queue-views" aria-label="清单视图"><button data-queue-mode="table" aria-pressed="${!isStoryboard}">视频卡片</button><button data-queue-mode="storyboard" aria-pressed="${isStoryboard}">分镜墙</button></div>
      </div>
      ${selectedCount ? `<div class="batch-bar"><span>已勾选 <b>${selectedCount}</b> 条任务</span><button class="primary tiny" data-action="batch-complete">批量标记完成</button><button class="tiny" data-action="batch-clear">取消选择</button></div>` : ''}
      ${!visibleGroups.length ? '<p class="empty">当前筛选条件下暂无任务条目。</p>' : isStoryboard ? '<div id="storyboard"></div>' : `<div class="task-queue">${records}</div>`}`;
    if (visibleGroups.length) {
      if (isStoryboard) renderStoryboard(visibleGroups, statusTag);
      else {
        const job = state.storyboardLoad = new AbortController();
        renderStoryboardFrames(job.signal);
      }
    }
    const rowEls = [...document.querySelectorAll('#list-view .task-row')];
    state.listRows = rowEls.map(element => Number(element.dataset.row));
    if (state.listIndex >= state.listRows.length) state.listIndex = Math.max(0, state.listRows.length - 1);
    paintListFocus();
  }

  function batchComplete() {
    const rows = [...state.selected].filter(row => taskRows().includes(row)).sort((a,b)=>a-b);
    if (!rows.length) { toast('没有选择条目。'); return; }
    const statusColumn = state.config.fields.status;
    let done = 0, skipped = 0;
    for (const row of rows) {
      if (validateRow(row).length) { skipped += 1; continue; }
      state.completed[rowKey(row)] = true;
      if (statusColumn) {
        const record = addedRecord(row);
        if (record) record.cells[statusColumn] = {value:'已标注',type:'inlineStr'};
        else {
          const address = statusColumn + row;
          const original = String(dataSheet().cells.get(address)?.value || '');
          if (original !== '已标注') {
            state.patches[patchKey(dataSheet(),address)] = {sheet:state.config.sheet,path:dataSheet().path,address,value:'已标注',type:'inlineStr',original,role:'status'};
          }
        }
      }
      done += 1;
    }
    state.selected.clear();
    saveDraft();
    renderList();
    toast('批量完成 ' + done + ' 条' + (skipped ? '，跳过 ' + skipped + ' 条（有校验问题）' : '') + '。');
  }

  function paintListFocus() {
    const rows = [...document.querySelectorAll('#list-view .task-row')];
    rows.forEach((element, index) => element.classList.toggle('focused', index === state.listIndex));
    rows[state.listIndex]?.scrollIntoView({block:'nearest'});
  }

  function renderStoryboard(groups,statusTag) {
    const entries = groups.flatMap(group => group.matching.map(item => ({...item, name:group.name})));
    const pageSize = 12;
    const last = Math.ceil(entries.length / pageSize) - 1;
    const page = state.storyboardPage = Math.max(0, Math.min(last,state.storyboardPage));
    const shown = entries.slice(page * pageSize,(page+1) * pageSize);
    $('#storyboard').innerHTML = `
      <div class="storyboard-grid">${shown.map(({row,status,issue,name}) => `
        <button class="storyboard-card" data-row="${row}" ${issue ? 'data-review-issue' : ''} aria-label="打开第 ${row} 行，${escapeHtml(annotationTypeLabel(row))}">
          <span class="storyboard-frame" aria-hidden="true"><span data-frame-label>正在读取画面</span><canvas width="320" height="180" data-frame-row="${row}" hidden></canvas></span>
          <span class="storyboard-caption"><strong>${escapeHtml(annotationTypeLabel(row))} · ${rowTimeLabel(row)}</strong><small>${escapeHtml(name)} · 第 ${row} 行</small>${statusTag(status)}</span>
        </button>`).join('')}</div>
      ${last ? `<div class="storyboard-page"><button data-story-page="${page-1}" ${!page ? 'disabled' : ''}>上一页</button><span>${page+1} / ${last+1}</span><button data-story-page="${page+1}" ${page === last ? 'disabled' : ''}>下一页</button></div>` : ''}`;
    const job = state.storyboardLoad = new AbortController();
    renderStoryboardFrames(job.signal);
  }

  function waitForPreviewFrame(video, signal, start) {
    return new Promise(resolve => {
      const ready = () => {
        if (video.readyState >= 2 && !video.seeking) finish(true);
      };
      const fail = () => finish(false);
      const timer = setTimeout(fail,4500);
      const finish = ok => {
        clearTimeout(timer);
        for (const event of ['loadeddata','seeked']) video.removeEventListener(event,ready);
        video.removeEventListener('error',fail);
        signal.removeEventListener('abort',fail);
        resolve(ok);
      };
      if (signal.aborted) { finish(false); return; }
      for (const event of ['loadeddata','seeked']) video.addEventListener(event,ready);
      video.addEventListener('error',fail);
      signal.addEventListener('abort',fail,{once:true});
      try { start(); ready(); } catch { finish(false); }
    });
  }

  async function renderStoryboardFrames(signal) {
    const preview = document.createElement('video');
    preview.preload = 'auto';
    preview.muted = true;
    preview.playsInline = true;
    let current = '';
    const failedSources = new Set();
    try {
      for (const canvas of document.querySelectorAll('[data-frame-row]')) {
        const row = Number(canvas.dataset.frameRow);
        let drawn = false;
        for (const candidate of mediaCandidates(row)) {
          if (signal.aborted) return;
          if (failedSources.has(candidate.source)) continue;
          if (current !== candidate.source) {
            const loaded = await waitForPreviewFrame(preview,signal,() => { preview.src = candidate.source; preview.load(); });
            current = loaded ? candidate.source : '';
            if (!loaded) { failedSources.add(candidate.source); continue; }
          }
          const {start,end} = rowRange(row);
          const milliseconds = start === null ? preview.duration*200 : start + (end > start ? Math.min(1000,(end-start)/2) : 0);
          const time = Math.max(0,Math.min(preview.duration-.05,milliseconds/1000));
          if (!Number.isFinite(time)) continue;
          const ready = await waitForPreviewFrame(preview,signal,() => { preview.currentTime = time; });
          if (signal.aborted) return;
          if (!ready || !preview.videoWidth) continue;
          const scale = Math.min(canvas.width/preview.videoWidth,canvas.height/preview.videoHeight);
          const width = preview.videoWidth*scale;
          const height = preview.videoHeight*scale;
          canvas.getContext('2d').drawImage(preview,(canvas.width-width)/2,(canvas.height-height)/2,width,height);
          canvas.hidden = false;
          drawn = true;
          break;
        }
        const label = canvas.previousElementSibling;
        const hasFallbackPoster = !!canvas.parentElement?.querySelector('.poster-fallback-img:not([hidden])');
        label.hidden = drawn || hasFallbackPoster;
        if (!drawn && !hasFallbackPoster) label.textContent = '暂无预览画面';
      }
    } finally {
      preview.removeAttribute('src');
      preview.load();
    }
  }

  function showList() { if (!state.workbook) return; if (qc) { qc.showList(); return; } showView('list'); renderList(); }

  function secondsValue(value) {
    if (String(value).trim() === '') return null;
    const parts = String(value).split(':');
    const seconds = parts.length > 1 ? parts.reduce((sum,part) => sum*60+Number(part),0) : Number(value);
    return Number.isFinite(seconds) ? Math.round(seconds*1000) : null;
  }

  function rowRange(row = state.row) { return { start:secondsValue(valueOf('start',row)), end:secondsValue(valueOf('end',row)) }; }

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
    const columns = [...sheet.cells.keys()].filter((address) => Number(address.match(/\d+/)[0]) === sheet.rows[0]).map((address) => address.match(/[A-Z]+/)[0]).sort((a,b) => columnNumber(a)-columnNumber(b));
    const rows = [...new Set([...sheet.rows,...Object.keys(state.termEdits[sheet.path] || {}).map(Number)])].sort((a,b)=>a-b);
    return rows.map((row) => columns.map((column) => ({ address:`${column}${row}`, value:state.termEdits[sheet.path]?.[row]?.[column] ?? sheet.cells.get(`${column}${row}`)?.value ?? '' })));
  }

  function fieldMarkup(role,choices,{guide = '', placeholder = ''} = {}) {
    const address = fieldAddress(role);
    if (!address) return '';
    const value = valueOf(role);
    const changed = !!addedRecord() || !!state.patches[patchKey(dataSheet(),address)];
    const readonly = cellReadOnly(address);
    const isTime = ['start','end'].includes(role);
    const timeMs = isTime ? secondsValue(value) : null;
    const lockedQuestion = role === 'question' && !readonly && !addedRecord() && String(dataSheet().cells.get(address)?.value || '').trim() !== '' && !state.unlockedQuestion[state.row];
    const isOptionalAnswer = role === 'answer' && ANSWERABILITY.indexOf(valueOf('answerability')) >= 2;
    const hint = isOptionalAnswer ? '选填补充说明（当前可回答性不强制要求标准答案）' : placeholder;
    const attrs = `data-field="${role}" id="edit-${role}" aria-describedby="field-error-${role}${guide ? ' guide-lead-video' : ''}"${hint ? ` placeholder="${escapeHtml(hint)}"` : ''}`;
    const label = role === 'description' ? '视频描述' : LABELS[role];
    const heading = choices || readonly || lockedQuestion ? `<span id="field-label-${role}">${label}</span>` : `<label for="edit-${role}">${label}</label>`;
    const options = choices ? [...new Set([...(choices.includes(value) || !value ? [] : [value]),...choices])] : [];
    let control;
    if (readonly) control = `<span class="field-readonly">${escapeHtml(value)}（只读）</span>`;
    else if (lockedQuestion) control = `<div class="preset-question"><p>${escapeHtml(value)}</p><button type="button" class="tiny ghost" data-action="unlock-question" title="解锁修改题目文本">✎ 改题</button></div>`;
    else if (choices) control = `<div class="choice-options" role="radiogroup" aria-labelledby="field-label-${role}">
        ${options.map((choice,index) => `<label class="choice"><input type="radio" name="choice-${role}" id="edit-${role}-${index}" data-field="${role}" value="${escapeHtml(choice)}" aria-describedby="field-error-${role}" ${choice === value ? 'checked' : ''}><span>${escapeHtml(choice)}</span></label>`).join('')}
      </div>`;
    else if (isTime) control = `<input ${attrs} value="${escapeHtml(value)}" inputmode="decimal" placeholder="秒 或 分:秒">`;
    else control = `<textarea ${attrs}>${escapeHtml(value)}</textarea>`;
    return `<div class="excel-field ${changed ? 'changed' : ''} ${isOptionalAnswer && !String(value).trim() ? 'compact-optional' : ''}" data-editor-role="${role}">
      <div class="field-heading">${heading}${isTime ? `<em class="time-fmt" data-time-fmt="${role}">${timeMs !== null ? formatTime(timeMs) : ''}</em>` : ''}<span class="badge-changed" ${changed ? '' : 'hidden'}>已修改</span><span class="cell-origin">${address}</span></div>
      ${readonly ? '' : guide}${control}<span id="field-error-${role}" class="field-error" hidden></span>
    </div>`;
  }

  function reflectValidation() {
    for (const field of document.querySelectorAll('[data-editor-role]')) {
      const role = field.dataset.editorRole;
      const error = state.errors.find(issue => issue.role === role);
      const message = field.querySelector('.field-error');
      for (const control of field.querySelectorAll('[data-field], [role="radiogroup"]')) {
        control.classList.toggle('invalid',!!error);
        control.setAttribute('aria-invalid',String(!!error));
      }
      message.hidden = !error;
      message.textContent = error?.message || '';
    }
  }

  function focusEditorField(role) {
    const field = role ? fieldControl(role) : $('#editor-content [data-field]');
    const target = field || $('#editor-title');
    target.focus({preventScroll:true});
    const scroll = target.closest('#insp-body, .editor-scroll');
    const withinPane = scroll && scroll.scrollHeight > scroll.clientHeight;
    const {top,bottom} = target.getBoundingClientRect();
    const bounds = withinPane ? scroll.getBoundingClientRect() : {top:0,bottom:($('.statusbar, .panel-foot')?.getBoundingClientRect().top || innerHeight)};
    if (top < bounds.top + 5 || bottom > bounds.bottom - 5) target.scrollIntoView({block:'nearest'});
    return target;
  }

  function fieldControl(role) {
    const field = document.querySelector(`[data-editor-role="${role}"]`);
    return field?.querySelector('input:checked') || field?.querySelector('[data-field]');
  }

  function showRowIssues(errors,focus = true) {
    state.errors = errors;
    if (errors.length && !state.checkedRows[rowKey()]) {
      state.checkedRows[rowKey()] = true;
      scheduleSave();
    }
    reflectValidation();
    updateStatus();
    if (focus && errors.length) {
      const first = errors[0];
      focusEditorField(first.role);
      toast(first.message);
    }
  }

  const xlsxContext = () => ({ sheets:state.workbook.sheets, parts:state.workbook.parts });
  const sourceDropdown = (role) => window.FramewordsXlsx?.columnDropdown(dataSheet(), state.config.fields[role], state.config.header+1, xlsxContext()) || null;
  const tagSystem = window.FramewordsTags.create({ state, $, escapeHtml, toast, auxiliaryRows, fieldAddress, cellReadOnly, valueOf, setField, taskRows, saveDraft, sourceDropdown:(role)=>sourceDropdown(role), renderEditor:()=>renderEditor(), openPanel:()=>openTagControls(), openRow:(row)=>openRow(row), rowLabel:(row)=>issueRowLabel(row), setFieldAt:(role,row,value)=>setFieldAt(role,row,value), needMapping:(title,detail)=>needMapping(title,detail) });
  const renderTags = () => tagSystem.render();
  const tagOptions = () => tagSystem.options();
  const tagSeparator = () => tagSystem.separator();
  const renderCustomTags = () => tagSystem.renderSummary();
  // 回写预览看板与映射页的标签体系卡片见 export_board.js（两个工作台共用）。
  const board = window.FramewordsBoard.create({ state, escapeHtml, labels:LABELS, tagSystem, termChanges:() => termChanges(), dropdownSummary:() => dropdownSummaryMarkup(), rerenderMapping:() => renderMapping(), backLabel:'返回视频任务', foot:'每条新增标注追加一行，重复视频编号和地址，只写映射字段，不复制其他列或公式。新增标注需先保存，未保存草稿不会被默默导出。整段描述时间留空。公式请在 Excel 中重新计算。' });
  function dropdownSpecs() {
    return [['tags',tagOptions().options,true],['qcResult',['通过','修改后通过','驳回'],false],['type',TYPE_NAMES,false],['answerability',ANSWERABILITY,false],['source',['视觉','声音','视听共同'],false],['scope',['整段','分段'],false]]
      .filter(([role,options])=>state.config.fields[role] && options.length)
      .map(([role,options,multi])=>({ role, column:state.config.fields[role], label:LABELS[role], options, multi }));
  }
  function dropdownSummaryMarkup() {
    if (!window.FramewordsXlsx) return '';
    const items = dropdownSpecs().map(spec=>{
      const source = sourceDropdown(spec.role);
      if (!source) return `<li><b>${escapeHtml(spec.label)}（${spec.column}列）</b><span>导出时生成下拉 · ${spec.options.length} 项</span></li>`;
      const customSet = new Set(spec.role === 'tags' ? tagOptions().custom : []);
      const onlySource = source.options.filter(option=>!spec.options.includes(option));
      const onlyPlatform = spec.options.filter(option=>!source.options.includes(option) && !customSet.has(option));
      const customNote = customSet.size ? ` · 含自定义 ${customSet.size} 项` : '';
      const diff = onlySource.length || onlyPlatform.length;
      return `<li class="${diff ? 'warn' : ''}"><b>${escapeHtml(spec.label)}（${spec.column}列）</b><span>沿用原表下拉 · ${source.options.length} 项${customNote}${diff ? ` · 选项有差异` : ''}</span></li>`;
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
  const splitTags = (value) => String(value || '').split(/[、,，;；]/).map(tag=>tag.trim()).filter(Boolean);
  function renderTagControls() {
    if ($('#tag-system-menu').hidden) return;
    $('#tag-system-content').innerHTML = '<input id="tag-search" type="search" class="tag-search" placeholder="搜索标签…" aria-label="搜索标签">' + renderTags();
    const trigger = document.querySelector('[data-action="tags"]');
    renderCustomTags();
    const selected = String(valueOf('tags')).split(/[、,，;；]/).filter(tag=>tag.trim()).length;
    if (trigger) trigger.textContent = selected ? `选择标签 · ${selected}` : '选择标签';
  }

  function openTagControls() {
    const panel = $('#tag-system-menu');
    panel.hidden = false;
    renderTagControls();
    panel.scrollIntoView({block:'nearest'});
    $('#tag-search')?.focus({preventScroll:true});
  }

  function renderTermPicker() {
    const picker = $('#annotation-term');
    if (!picker) return;
    const previous = picker.value;
    const terms = auxiliaryRows('index').slice(1);
    picker.innerHTML = '<option value="">选择标注词条</option>'+terms.map(row=>`<option value="${escapeHtml(row[1]?.value || row[0]?.value || '')}">${escapeHtml(row[0]?.value || row[1]?.value || '')}</option>`).join('');
    if ([...picker.options].some(option=>option.value === previous)) picker.value = previous;
    picker.disabled = !terms.length;
    $('[data-action="insert-term"]').disabled = !picker.value;
  }

  function playbackRange() {
    const range = rowRange();
    if (range.start !== null && range.end !== null && range.end-range.start >= 100) return range;
    return {start:0,end:state.duration};
  }

  function updateRecordSaveStatus() {
    if (state.row && !qc) window.FramewordsIO.updateRecordStatus(!!state.completed[rowKey()], !!state.errors.length);
  }

  function renderRecordActions() {
    if (qc) { qc.renderActions(); return; }
    updateRecordSaveStatus();
    const rows = videoRows();
    const savedCount = rows.filter(row => state.completed[rowKey(row)]).length;
    const progressText = $('#wb-progress-text');
    const progressBar = $('#wb-progress-bar');
    if (progressText) progressText.textContent = `${savedCount} / ${rows.length} 已保存`;
    if (progressBar) progressBar.style.width = `${rows.length ? Math.round(savedCount/rows.length*100) : 0}%`;
  }

  function annotationOptionLabel(row,index) {
    const time = rowTimeLabel(row);
    return `第 ${index+1} 条 · ${annotationTypeLabel(row)}${time === '整段' ? '' : ' · '+time} · Excel ${row} 行${state.completed[rowKey(row)] ? ' · 已保存' : ''}`;
  }

  function compactRange(row) {
    const range = rowRange(row);
    if (range.start === null || range.end === null) return '整段';
    return `${String(Math.floor(range.start/60000)).padStart(2,'0')}:${String(Math.round(range.start/1000%60)).padStart(2,'0')}`;
  }

  function recordPillsMarkup(rows) {
    return rows.map((row,index) => {
      const saved = !!state.completed[rowKey(row)];
      return `<button class="pill ${saved ? 'done' : ''}" data-row="${row}" data-type="${typeOf(row)}" ${row === state.row ? 'aria-current="true"' : ''} title="${escapeHtml(annotationOptionLabel(row,index))}"><i></i>${index+1} ${escapeHtml(annotationTypeLabel(row))}<em>${escapeHtml(compactRange(row))}</em></button>`;
    }).join('');
  }

  function renderVideoRail(videos,current) {
    const items = new Map();
    for (const row of taskRows()) {
      const key = videoKey(row);
      if (!items.has(key)) items.set(key,{name:(videoReference(row).split(/[\\/]/).pop()||'待绑定视频'),id:valueOf('id',row),total:0,saved:0});
      const item = items.get(key);
      item.total += 1;
      if (state.completed[rowKey(row)]) item.saved += 1;
    }
    $('#video-rail').innerHTML = videos.map(row => {
      const key = videoKey(row);
      const item = items.get(key) || {name:'待绑定视频',id:'',total:0,saved:0};
      const pct = item.total ? Math.round(item.saved/item.total*100) : 0;
      return `<button class="vcard" data-video-open="${row}" aria-current="${key === current}">
        <span class="n">${escapeHtml(item.name)}</span>
        <span class="m"><span>${escapeHtml(item.id||'—')}</span><span>·</span><span>${item.saved}/${item.total} 已保存</span></span>
        <span class="bar"><i style="width:${pct}%"></i></span>
      </button>`;
    }).join('');
    const list = [...items.values()];
    const total = list.reduce((sum,item) => sum+item.total,0);
    const saved = list.reduce((sum,item) => sum+item.saved,0);
    const done = videos.filter(row => state.videoCompleted[videoKey(row)]).length;
    $('#rail-count').textContent = `共 ${videos.length} 个`;
    $('#rail-foot').textContent = `合计 ${saved} / ${total} 条 · ${done} 个视频完成`;
  }

  function syncFlagButton() {
    const btn = $('#flag-btn');
    if (!btn || !state.workbook || !state.row) return;
    const on = !!window.FramewordsIO?.isFlagged(state.workbook.hash, rowKey());
    btn.classList.toggle('flagged', on);
    btn.textContent = on ? '⚑ 已存疑' : '⚑ 存疑';
    btn.title = on ? window.FramewordsIO.flagReason(state.workbook.hash,rowKey()) || '取消存疑' : '记录原因并继续标注';
  }

  const flow = window.FramewordsFlow;
  const pendingQueue = flow.queue(state, taskRows, rowKey, videoKey);
  flow.bind(QC_MODE, () => {
    if (state.view !== 'work' || !state.row) return;
    if (qc) { qc.jumpPending(); return; }
    const next = pendingQueue.next();
    if (next !== undefined) { openRow(next, { focus:true }); return; }
    toast(pendingQueue.hasFlags() ? '没有其他待标任务，清单中还有存疑项。' : '没有其他待标任务。');
  });

  function toggleRowFlag(reason) {
    if (qc || !state.workbook || !state.row || !window.FramewordsIO) return;
    if (!window.FramewordsIO.isFlagged(state.workbook.hash, rowKey()) && reason === undefined) {
      const dialog = $('#flag-dialog');
      dialog.querySelector('form').reset();
      dialog.showModal();
      return;
    }
    if (!saveDraft()) return;
    const flagged = window.FramewordsIO.toggleFlag(state.workbook.hash, rowKey(), reason);
    syncFlagButton();
    renderStrip();
    if (flagged) {
      const next = pendingQueue.next();
      if (next !== undefined && openRow(next, { saved: true, focus:true })) toast('已存疑，进入下一条待标任务。');
      else { state.filter = '存疑'; state.listQuery = ''; showList(); toast('已存疑，可在清单中继续处理。'); }
    } else {
      toast('已取消存疑标记。');
    }
  }

  function renderTagSummary() {
    const slot = $('#editor-tag-slot') || $('#tag-field');
    if ($('#editor-tag-slot') && $('#tag-field')) $('#tag-field').innerHTML = '';
    if (!slot) return;
    slot.innerHTML = fieldAddress('tags') ? tagSystem.quickMarkup({ label: LABELS.tags }) : '';
    syncFlagButton();
  }

  function switchAnnotation(offset,options) {
    const rows = videoRows().sort((a,b)=>a-b);
    const row = rows[rows.indexOf(state.row)+offset];
    return row !== undefined && openRow(row,options);
  }

  function trackLayout() {
    const key = `${state.workbook.hash}:${videoKey()}`;
    const layout = state.trackLayouts[key] ||= {count:3, assignments:{}};
    layout.tracks ||= Array.from({length:layout.count},(_,index)=>index);
    layout.names ||= {};
    return layout;
  }

  function showTrackMenu(options) {
    const panel = $(options.panel);
    const anchor = $(options.anchor).getBoundingClientRect();
    panel.showPopover();
    panel.style.left = `${Math.max(8,Math.min(innerWidth-panel.offsetWidth-8,anchor.right-panel.offsetWidth))}px`;
    panel.style.top = `${Math.max(8,Math.min(innerHeight-panel.offsetHeight-8,anchor.bottom+7))}px`;
  }

  function openTrackAddition() {
    const layout = trackLayout();
    $('#new-track-name').value = `轨道${layout.count+1}`;
    showTrackMenu({panel:'#add-track-menu',anchor:'[data-action="add-track"]'});
    $('#new-track-name').focus();
    $('#new-track-name').select();
  }

  function addTrack() {
    const name = $('#new-track-name').value.trim();
    if (!name) { $('#new-track-name').value=''; $('#new-track-name').reportValidity(); return; }
    const layout = trackLayout();
    const track = layout.count;
    layout.tracks.push(track);
    layout.names[track] = name;
    layout.count += 1;
    $('#add-track-menu').hidePopover();
    saveLayout(); renderTimeline(); renderEditor();
    toast(`已添加「${name}」，可在“所在轨道”中分配标注。`);
  }

  function trackName(track) {
    return trackLayout().names[track] || ['描述','问答','事件'][track] || `轨道${track+1}`;
  }

  function assignedTrack(row,layout) {
    const track = layout.assignments[row] ?? Math.max(0,TYPE_NAMES.indexOf(typeOf(row)));
    return layout.tracks.includes(track) ? track : layout.tracks[0];
  }

  function openTrackDeletion() {
    const layout = trackLayout();
    const panel = $('#delete-track-menu');
    $('#delete-track-select').innerHTML = layout.tracks.map(track=>
      `<option value="${track}">${escapeHtml(trackName(track))}</option>`).join('');
    $('#confirm-delete-track').disabled = layout.tracks.length === 0;
    $('#delete-track-note').textContent = layout.tracks.length === 0
      ? '当前没有轨道。'
      : '标注将保留。全部轨道删空后，可添加新轨道继续分配。';
    showTrackMenu({panel:'#delete-track-menu',anchor:'[data-action="delete-track-menu"]'});
  }

  function deleteTrack() {
    const layout = trackLayout();
    if (!layout.tracks.length) return;
    const track = Number($('#delete-track-select').value);
    const name = trackName(track);
    layout.tracks = layout.tracks.filter(item=>item !== track);
    for (const row of videoRows()) {
      if (layout.assignments[row] === track) delete layout.assignments[row];
    }
    delete layout.names[track];
    if (!layout.tracks.length) {
      layout.count = 0;
      layout.assignments = {};
      layout.names = {};
    }
    $('#delete-track-menu').hidePopover();
    saveLayout(); renderTimeline(); renderEditor();
    toast(`已删除「${name}」，标注已保留。`);
  }

  function trackSelectorMarkup() {
    const layout = trackLayout();
    return `<label class="track-selector">所在轨道<select id="record-track" aria-label="当前标注所在轨道"><option value="">按类型自动分配</option>${layout.tracks.map(i=>`<option value="${i}" ${layout.assignments[state.row] === i ? 'selected' : ''}>${escapeHtml(trackName(i))}</option>`).join('')}</select></label>`;
  }

  function requiredNewFields(type, scope) {
    const roles = ['id','video'];
    if (type !== state.config.defaultType || state.config.fields.type) roles.push('type');
    if (type === TYPE_NAMES[0]) roles.push('description');
    if (type === TYPE_NAMES[1]) roles.push('question','answer');
    if (type === TYPE_NAMES[2]) roles.push('eventName','eventDescription','category');
    if (scope !== '整段') roles.push('start','end');
    return roles;
  }

  function addAnnotation(options) {
    const {type,scope,copy} = options;
    const missing = requiredNewFields(type,scope).filter(role=>!state.config.fields[role]);
    if (dataSheet().protected || missing.length) { const message = dataSheet().protected ? '受保护的工作表不能追加标注。' : `原表缺少映射列：${missing.map(role=>LABELS[role]).join('、')}，请先调整映射。`; $('#new-annotation-error').textContent = message; toast(message); return false; }
    const sourceRow = state.row;
    const groupFirst = videoRows()[0];
    const row = Math.max(state.config.header, ...dataSheet().rows, ...state.addedRows.filter(record=>record.path === dataSheet().path).map(record=>record.row))+1;
    if (row > 1048576) { toast('已达到Excel最大行数，无法追加。'); return false; }
    const cells = {};
    const put = (role,value) => { if (state.config.fields[role]) cells[state.config.fields[role]] = {value:String(value),type:['start','end'].includes(role) && value !== '' ? 'n':'inlineStr'}; };
    for (const role of ['id','video','rule']) put(role,role === 'video' ? videoReference(groupFirst) : valueOf(role,groupFirst));
    put('type',type); put('scope',scope); put('source','视觉'); put('status','待处理');
    if (type === TYPE_NAMES[1]) put('answerability',ANSWERABILITY[0]);
    if (scope !== '整段') { const start = Math.min(Math.max(0,Math.round($('#video').currentTime*1000)),Math.max(0,state.duration-100)); put('start',(start/1000).toFixed(3)); put('end',(Math.min(state.duration,start+2000)/1000).toFixed(3)); }
    if (copy) for (const role of Object.keys(LABELS).filter(role=>!['id','video','type','scope','status'].includes(role))) put(role,valueOf(role,sourceRow));
    const identity = videoReference(sourceRow) || addedRecord(sourceRow)?.videoIdentity || `row:${sourceRow}`;
    state.addedRows.push({path:dataSheet().path,sheet:dataSheet().name,row,cells,scope,videoIdentity:identity,styleRow:sourceRow});
    delete state.videoCompleted[videoKey(sourceRow)];
    openRow(row); scheduleSave();
    requestAnimationFrame(() => focusEditorField());
    return true;
  }

  function createAnnotation() {
    const type = $('#new-annotation-type').value;
    const scope = type === TYPE_NAMES[0] ? $('#new-description-scope').value : '分段';
    if (addAnnotation({type,scope,copy:false})) $('#new-annotation-dialog').close();
  }

  function copyAnnotation() {
    addAnnotation({type:typeOf(state.row),scope:typeOf(state.row) === TYPE_NAMES[0] ? descriptionScope() : '分段',copy:true});
  }

  function deleteAnnotation() {
    const row = state.row;
    const sheet = dataSheet();
    const added = addedRecord();
    const message = added
      ? '删除当前标注？'
      : `删除当前标注？导出副本将移除「${sheet.name}」第 ${row} 行的内容，其他行仍在原坐标。`;
    if (!confirm(message)) return;
    const fallback = videoRows().find(candidate=>candidate !== row);
    const key = videoKey();
    if (added) state.addedRows = state.addedRows.filter(record=>record!==added);
    else {
      state.deletedRows.push({path:sheet.path,sheet:sheet.name,row});
      for (const patch of Object.values(state.patches)) {
        if (patch.path === sheet.path && Number(patch.address.match(/\d+$/)[0]) === row) {
          delete state.patches[patchKey(sheet,patch.address)];
        }
      }
    }
    delete trackLayout().assignments[row];
    saveLayout();
    delete state.completed[rowKey(row)];
    delete state.checkedRows[rowKey(row)];
    delete state.videoCompleted[key];
    state.row = null;
    if (fallback) openRow(fallback);
    else { $('#video').pause(); showList(); }
    saveDraft();
  }

  function completeVideo() {
    const rows = videoRows();
    const invalid = rows.find(row=>validateRow(row).length || !state.completed[rowKey(row)]);
    if (invalid && openRow(invalid,{review:true})) {
      if (!state.errors.length) toast('请保存这条标注，再完成当前视频。');
      return;
    }
    if (invalid) return;
    const key = videoKey(); state.videoCompleted[key] = true;
    if (!saveDraft()) { delete state.videoCompleted[key]; return; }
    renderWorkHeader(); toast('当前视频已完成标注，可以切换到下一视频。');
  }

  function renderEditor() {
    const type = typeOf(state.row);
    const isDescription = type === TYPE_NAMES[0];
    const whole = isDescription && descriptionScope() === '整段';
    let content = '';
    let metadata = '';
    if (isDescription) {
      content = fieldMarkup('description', null, {
        guide:window.FramewordsWritingGuide.markup('video', {whole}),
        placeholder:whole ? '先写主要人物或物体在哪里，再写发生了什么。' : '只写选中片段里发生的动作和镜头变化。',
      });
      metadata = fieldMarkup('scope',['整段','分段']);
    }
    if (type === TYPE_NAMES[1]) {
      content = `${fieldMarkup('question')}${fieldMarkup('answer')}`;
      metadata = fieldMarkup('answerability',ANSWERABILITY);
    }
    if (type === TYPE_NAMES[2]) {
      content = `${fieldMarkup('eventName')}${fieldMarkup('eventDescription')}`;
      metadata = fieldMarkup('category');
    }
    $('#editor-title').textContent = type;
    $('#editor-title').dataset.type = type;
    $('#editor-content').innerHTML = `<div id="record-edit-anchor">${content || '<p class="unavailable">请先映射内容列。</p>'}<div class="term-rail" id="term-rail"></div><div class="tag-field" id="editor-tag-slot"></div><div class="editor-metadata">${metadata}${fieldMarkup('source',['视觉','声音','视听共同'])}</div></div>`;
    $('#timing-tools').innerHTML = whole ? '<p>整段视频描述（无需填写起止时间）</p>' : `<div class="range-group">
      <div class="range-fields">${fieldMarkup('start')}${fieldMarkup('end')}${trackSelectorMarkup()}</div>
      <div class="range-shortcuts">
        <button data-action="range-now" aria-keyshortcuts="I" title="设为起点（播放中不中断）">设起点 <kbd>I</kbd></button>
        <button data-action="range-end" aria-keyshortcuts="O" title="设为终点并暂停">设终点 <kbd>O</kbd></button>
        <button data-action="play-range" title="循环播放本片段 (Alt+P)">▶ 片段</button>
        <span class="dur-label">时长</span>
        <span class="dur-group">
          <button data-duration="1" title="设为 1 秒">1s</button><button data-duration="2" title="设为 2 秒">2s</button><button data-duration="3" title="设为 3 秒">3s</button><button data-duration="5" title="设为 5 秒">5s</button>
        </span>
      </div>
    </div>`;
    state.coords = [...document.querySelectorAll('#editor-content [data-editor-role]')]
      .map(node => fieldAddress(node.dataset.editorRole)).filter(Boolean)
      .concat(fieldAddress('tags') ? [fieldAddress('tags')] : []).join(' ');
    reflectValidation();
    renderTagControls();
    renderTagSummary();
    renderTermPicker();
    renderTermRail();
    qc?.decorateEditor();
    live?.decorateEditor();
  }

  const navVideos = () => videoTasks().filter(row => !qc || !qc.hasBatch() || videoRows(row).some(qc.isSampled));

  function renderWorkHeader() {
    const current = videoKey();
    const videos = navVideos();
    const index = videos.findIndex(row => videoKey(row) === current);
    const rows = videoRows().sort((a,b)=>a-b);
    const visibleRows = rows.filter(row => !qc || !qc.hasBatch() || qc.isSampled(row) || row === state.row);
    const recordIndex = visibleRows.indexOf(state.row);
    const switchSelect = $('#video-switch');
    if (switchSelect) {
      switchSelect.innerHTML = videos.map(row => {
        const name = BUNDLED_MEDIA.find(item => item.source === videoReference(row))?.title || videoReference(row).split(/[\\/]/).pop() || '待绑定视频';
        const id = valueOf('id',row);
        return `<option value="${row}" ${videoKey(row) === current ? 'selected' : ''}>${escapeHtml([id,name].filter(Boolean).join(' · '))}</option>`;
      }).join('');
    }
    const prev = $('#prev-video'); const next = $('#next-video');
    if (prev) prev.disabled = index <= 0;
    if (next) next.disabled = index >= videos.length-1;
    const firstRow = rows[0];
    $('#video-id-chip').textContent = (firstRow !== undefined ? valueOf('id',firstRow) : '') || '';
    $('#video-duration-chip').textContent = state.duration ? formatTime(state.duration) : '';
    $('#media-source-chip').textContent = state.mediaLoad?.current?.label || '待绑定';
    $('#task-heading').textContent = qc ? qc.groupProgress(rows) : `视频 ${index+1}/${videos.length}${state.videoCompleted[current] ? ' · 已完成' : ''}`;
    const totalLabel = $('#record-total');
    if (totalLabel) totalLabel.textContent = String(visibleRows.length);
    $('#record-counter').innerHTML = `第 <b>${recordIndex+1}</b> / 共 ${visibleRows.length} 条`;
    const savedCount = rows.filter(row => state.completed[rowKey(row)]).length;
    const progressText = $('#wb-progress-text'); const progressBar = $('#wb-progress-bar');
    if (!qc) {
      if (progressText) progressText.textContent = `${savedCount} / ${rows.length} 已保存`;
      if (progressBar) progressBar.style.width = `${rows.length ? Math.round(savedCount/rows.length*100) : 0}%`;
    }
    renderVideoFacts();
    renderStrip();
    renderRecordActions();
  }

  function renderStrip() {
    const strip = $('#record-strip');
    if (!strip) return;
    const rows = videoRows().sort((a,b)=>a-b).filter(row => !qc || !qc.hasBatch() || qc.isSampled(row) || row === state.row);
    strip.innerHTML = rows.map((row,index) => {
      const saved = !!state.completed[rowKey(row)];
      const flagged = !!window.FramewordsIO?.isFlagged(state.workbook?.hash, rowKey(row));
      const rejected = !saved && valueOf('status',row) === '质检驳回';
      const checked = saved || state.checkedRows[rowKey(row)];
      const issue = checked && validateRow(row).length > 0;
      const prefix = qc ? qc.optionPrefix(row) : '';
      return `<button class="rec-chip${row === state.row ? ' on' : ''}${!qc && saved ? ' done' : ''}${!qc && flagged ? ' flagged' : ''}${!qc && rejected ? ' rejected' : ''}${issue ? ' issue' : ''}" data-row="${row}" data-type="${typeOf(row)}" title="${escapeHtml(annotationOptionLabel(row,index))}">
        <b>${prefix}${index+1}</b>${flagged ? '⚑ ' : ''}${escapeHtml(annotationTypeLabel(row))}<em>${escapeHtml(compactRange(row))}</em>
      </button>`;
    }).join('') + (qc ? '' : '<button class="rec-chip add" data-action="new-record">＋ 新增</button>');
    const current = strip.querySelector('.rec-chip.on');
    if (current && state.scrollRow) {
      const item = current.getBoundingClientRect();
      const bounds = strip.getBoundingClientRect();
      if (item.left < bounds.left) strip.scrollLeft += item.left - bounds.left;
      if (item.right > bounds.right) strip.scrollLeft += item.right - bounds.right;
      state.scrollRow = false;
    }
  }

  const RESUME_KEY = 'framewords-resume-v1';

  function saveResume(time = Math.round(($('#video')?.currentTime || 0) * 1000)) {
    if (!state.workbook || !state.row) return;
    try {
      localStorage.setItem(RESUME_KEY + ':' + state.workbook.hash, JSON.stringify({
        hash: state.workbook.hash,
        row: state.row,
        time
      }));
    } catch (error) { /* 忽略 */ }
  }

  function readResume() {
    try {
      if (!state.workbook) return null;
      const data = JSON.parse(localStorage.getItem(RESUME_KEY + ':' + state.workbook.hash) || localStorage.getItem(RESUME_KEY) || 'null');
      if (!data || !state.workbook || data.hash !== state.workbook.hash) return null;
      if (!taskRows().includes(Number(data.row))) return null;
      return data;
    } catch (error) { return null; }
  }

  const TERM_KEY = 'framewords-terms-v1';
  const TERM_USE_KEY = 'framewords-term-use-v1';

  function readLocalTerms() {
    try { return JSON.parse(localStorage.getItem(TERM_KEY) || '[]').filter(item => typeof item === 'string' && item.trim()); }
    catch (error) { return []; }
  }

  function writeLocalTerms(list) {
    try { localStorage.setItem(TERM_KEY, JSON.stringify(list.slice(0,300))); return true; }
    catch (error) { toast('词条保存失败：' + error.message); return false; }
  }

  function termUsage() {
    try { return JSON.parse(localStorage.getItem(TERM_USE_KEY) || '{}'); }
    catch (error) { return {}; }
  }

  function bumpTerm(text) {
    const map = termUsage();
    map[text] = (map[text] || 0) + 1;
    try { localStorage.setItem(TERM_USE_KEY, JSON.stringify(map)); } catch (error) { /* 忽略 */ }
  }

  function allTerms() {
    const tableRows = auxiliaryRows('index').slice(1);
    const local = readLocalTerms();
    const map = new Map();
    tableRows.forEach(row => {
      const text = String(row[1]?.value || row[0]?.value || '').trim();
      const name = String(row[0]?.value || '').trim();
      const sheetRow = Number(row[0]?.address?.match(/\d+$/)?.[0] || 0);
      if (text) map.set(`table:${sheetRow}:${text}`, {text, name, sheetRow, source:'table'});
    });
    local.forEach(text => {
      if (![...map.values()].some(item => item.text === text)) map.set(`local:${text}`, {text, name:'', sheetRow:0, source:'local'});
    });
    const use = termUsage();
    return [...map.values()].sort((a,b) => (use[b.text] || 0) - (use[a.text] || 0));
  }

  function renderTermRail() {
    const host = $('#term-rail');
    if (!host) return;
    const terms = allTerms().slice(0,8);
    host.innerHTML = `<span class="rail-label">提示词条</span>${terms.map(term => `<button class="term-chip" data-term="${escapeHtml(term.text)}" title="${escapeHtml(term.name ? `${term.name}：${term.text}` : term.text)}（${term.source === 'table' ? '索引表' : '本机快捷'}）">${escapeHtml((term.name || term.text).slice(0,14))}</button>`).join('')}<button class="term-chip manage" data-action="terms">＋管理</button>`;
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
    renderTermRail();
    renderTermMenu();
    renderTermPicker();
    if (!$('#drawer').hidden && state.drawer === 'index') showDrawer('index', $('#index-search')?.value || '');
    toast('索引表词条已保存，导出 Excel 时将同步写回。');
  }

  function termChanges() {
    return Object.entries(state.termEdits || {}).flatMap(([path,rows])=>{
      const sheet = state.workbook.sheets.find(item=>item.path === path);
      if (!sheet) return [];
      return Object.entries(rows).flatMap(([row,columns])=>Object.entries(columns).map(([column,value])=>{
        const original = sheet.rows.includes(Number(row)) ? sheet.cells.get(column+row)?.value ?? '' : null;
        return {sheet:sheet.name,path,sheetData:sheet,row:Number(row),column,address:column+row,value,original:original ?? '新增行',appended:original === null,label:sheet.name === state.config.tags ? '标签体系' : '词条索引'};
      })).filter(change=>change.appended || String(change.value) !== String(change.original));
    });
  }

  function exportTermEdits(parts) {
    const changes = termChanges();
    for (const path of new Set(changes.map(change=>change.path))) {
      const own = changes.filter(change=>change.path === path); const sheet = own[0].sheetData;
      let xml = fflate.strFromU8(parts[path]);
      for (const change of own.filter(item=>!item.appended)) xml = patchCellXml(xml,{address:change.address,value:change.value,type:'inlineStr'});
      const appended = [...new Set(own.filter(item=>item.appended).map(item=>item.row))].map(row=>({row,styleRow:sheet.rows[1] || sheet.rows[0],cells:Object.fromEntries(own.filter(item=>item.row === row).map(item=>[item.column,{value:item.value,type:'inlineStr'}]))}));
      if (appended.length) xml = appendWorksheetRows(xml,appended,sheet);
      parts[path] = fflate.strToU8(xml);
      if (appended.length) extendDataRanges(parts,sheet,appended);
    }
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
    renderTermMenu();
    renderTermRail();
    toast('已添加词条：' + value.slice(0,20));
  }

  function removeTerm(text) {
    const list = readLocalTerms().filter(item => item !== text);
    if (!writeLocalTerms(list)) return;
    renderTermMenu();
    renderTermRail();
  }

  function useTerm(text) {
    if (!text) return;
    insertIndex(text);
    bumpTerm(text);
    renderTermRail();
    renderTermMenu();
  }

  function inheritPrevious() {
    const rows = videoRows().sort((a,b)=>a-b);
    const index = rows.indexOf(state.row);
    if (index <= 0) { toast('这是本视频第一条，没有可复用的上一条。'); return; }
    const prev = rows[index-1];
    let changed = 0;
    for (const role of ['tags','source','category','answerability']) {
      if (!fieldAddress(role) || cellReadOnly(fieldAddress(role))) continue;
      const value = String(valueOf(role, prev)).trim();
      if (value && value !== String(valueOf(role)).trim()) { setField(role, value); changed++; }
    }
    renderEditor(); updateStatus(); renderStrip();
    toast(changed ? `复用了上一条的 ${changed} 项设置（标签/来源/分类/可回答性）。` : '上一条没有可复用的设置。');
  }

  function syncFillButton() {
    const on = document.body.classList.contains('fill-mode');
    const button = $('#fill-button');
    if (button) { button.setAttribute('aria-pressed', String(on)); button.textContent = on ? '完整显示' : '填充画面'; }
  }

  function toggleFocus(force) {
    const on = force ?? !document.body.classList.contains('focus-mode');
    if (on) {
      state.fillBeforeFocus = document.body.classList.contains('fill-mode');
      document.body.classList.add('fill-mode');
    } else {
      document.body.classList.toggle('fill-mode', !!(state.fillBeforeFocus === true));
    }
    syncFillButton();
    document.body.classList.toggle('focus-mode', on);
    const button = $('#focus-button');
    if (button) button.setAttribute('aria-pressed', String(on));
    const guide = $('#guide-dialog');
    if (on && guide?.open) guide.close();
    requestAnimationFrame(() => { renderTimeline(); });
  }
  function renderVideoFacts() {
    const facts = [['文件',videoReference().split(/[\\/]/).pop() || '待绑定'],['编号',valueOf('id') || '未提供'],['时长',state.duration ? formatTime(state.duration) : '等待加载'],['原表',state.config.sheet],['当前条目',`${addedRecord() ? '新增' : '原表'}第${state.row}行`],['播放来源',state.mediaLoad?.current?.label || '待绑定']];
    $('#video-facts').innerHTML = facts.map(([label,value])=>`<div class="video-fact"><span>${label}</span><strong>${escapeHtml(value)}</strong></div>`).join('');
  }

  function videoReference(row = state.row) {
    const cell = dataSheet().cells.get(fieldAddress('video',row));
    return String(cell?.link || valueOf('video',row)).trim();
  }

  const BUNDLED_MEDIA = [
    ...window.VideoPortfolioSample.media.map(media => ({...media, references: [media.source]})),
    {
      references: ['https://media.w3.org/2010/05/bunny/trailer.mp4', 'http://media.w3.org/2010/05/bunny/trailer.mp4'],
      source: 'samples/trial_20261126/media/bunny_trailer_33s.mp4'
    },
    {
      references: ['prototype/media/bunny_proxy.mp4'],
      source: 'prototype/media/bunny_proxy.mp4'
    },
    {
      references: ['rabbit_scene_8s.mp4'],
      source: 'samples/trial_20261126/media/rabbit_scene_8s.mp4'
    }
  ];

  function localReference(source) {
    return decodeURIComponent(new URL(source, document.baseURI).pathname).replace(/^\/(?=[A-Za-z]:)/, '');
  }

  function resolveMediaCandidates(options) {
    if (options.binding) return [{source: options.binding, label: '手动绑定视频'}];
    const imported = window.FramewordsIO.openLocalMedia(state.workbook, state.urls, options.reference);
    if (imported) return [{source:imported, label:'导入的本地视频'}];
    const reference = options.reference.replaceAll('\\', '/');
    const lowerRef = reference.toLowerCase();
    const baseName = lowerRef.split('/').pop();
    const candidates = [];
    for (const [relPath, url] of state.videoFolderPaths) {
      if (lowerRef === relPath || lowerRef.endsWith('/' + relPath)) {
        candidates.push({source: url, label: '已绑文件夹'});
        break;
      }
    }
    if (!candidates.length && baseName && state.videoFolder.has(baseName)) {
      candidates.push({source: state.videoFolder.get(baseName), label: '已绑文件夹'});
    }
    const fixture = BUNDLED_MEDIA.find(item => item.references.includes(reference)
      || item.references.includes(baseName)
      || reference === item.source || reference === localReference(item.source));
    if (fixture) candidates.push({source: fixture.source, label: '配套离线视频'});
    if (/^https?:\/\//i.test(reference)) candidates.push({source: reference, label: '原表网络链接'});
    if (options.embedded) candidates.push({source: options.embedded, label: '工作簿内嵌视频'});
    return candidates;
  }

  function bindVideoFiles(files) {
    let count = 0;
    for (const file of files) {
      if (!/^video\//.test(file.type) && !/\.(mp4|webm|mov|mkv|ogv|ogg|m4v)$/i.test(file.name)) continue;
      const url = URL.createObjectURL(file);
      state.urls.set(`folder:${file.webkitRelativePath || file.name}:${count}`, url);
      state.videoFolder.set(file.name.toLowerCase(), url);
      if (file.webkitRelativePath) {
        const parts = file.webkitRelativePath.replaceAll('\\', '/').toLowerCase().split('/');
        for (let i = 1; i < parts.length; i++) state.videoFolderPaths.set(parts.slice(i).join('/'), url);
      }
      count++;
    }
    if (!count) { toast('所选文件夹中没有可识别的视频文件。'); return; }
    state.videoDurations.clear();
    if (state.view === 'work' && state.row) setMedia(true);
    const referenced = new Set(state.workbook ? videoTasks().map(r => videoReference(r).replaceAll('\\', '/').split('/').pop().toLowerCase()).filter(Boolean) : []);
    const matched = [...referenced].filter(name => state.videoFolder.has(name)).length;
    toast(`已加载文件夹中 ${count} 个视频，自动匹配本表 ${matched} 个视频任务（不改动原表路径）。`);
  }

  function showMediaMessage(message) {
    const warning = $('#media-warning');
    warning.replaceChildren();
    const text = document.createElement('p'); text.textContent = message;
    const actions = document.createElement('div'); actions.className = 'media-recovery-actions';
    for (const [action,label] of [['bind-video-folder','绑定视频文件夹（推荐）'],['bind-media','选单个视频'],['retry-media','重试']]) {
      const button = document.createElement('button');
      if (action === 'bind-video-folder') button.className = 'primary';
      button.dataset.action = action; button.textContent = label;
      actions.append(button);
    }
    warning.append(text,actions); warning.hidden = false;
  }

  function loadMediaCandidate(candidate) {
    const video = $('#video');
    state.frameTable?.controller.abort();
    state.frameTable = null;
    clearTimeout(state.seekTimer);
    state.mediaLoad.current = candidate;
    state.mediaLoad.pendingSeek = true;
    state.duration = 0;
    $('#media-warning').hidden = true;
    video.src = candidate.source;
    video.load();
    renderVideoFacts();
    renderTimeline();
    updatePlayback();
    updateStatus();
  }

  function handleMediaError() {
    const video = $('#video');
    if (!video.error || !state.mediaLoad || !video.getAttribute('src')) return;
    const next = state.mediaLoad.remaining.shift();
    if (next) { loadMediaCandidate(next); return; }
    const reasons = {1:'播放被中止',2:'网络连接或视频数据传输失败',3:'浏览器无法解码此视频',4:'地址无法提供浏览器可播放的视频，或编码不受支持'};
    showMediaMessage(`视频加载失败：${reasons[video.error.code] || '未知媒体错误'}。请重试或绑定对应的本地文件。`);
  }

  function handleMediaReady() {
    const video = $('#video');
    const load = state.mediaLoad;
    if (state.view !== 'work' || !state.row || !load?.current || load.key !== videoKey() || !video.readyState || !Number.isFinite(video.duration)) return;
    $('#media-warning').hidden = true;
    state.duration = Math.round(video.duration*1000);
    state.videoDurations.set(load.key,state.duration);
    if (load.pendingSeek) {
      load.pendingSeek = false;
      if (state.resumeSeek !== null && state.resumeSeek !== undefined) { seekTo(state.resumeSeek); state.resumeSeek = null; }
      else seekTo(rowRange().start || 0);
    }
    renderVideoFacts();
    renderTimeline();
    updateStatus();
    scheduleFrameStrip();
  }

  const FRAME_COUNT = 10;

  function frameTime(index) {
    return Math.round(state.duration * (index + 0.5) / FRAME_COUNT);
  }

  function renderFrameStrip() {
    const host = $('#frame-strip');
    if (!host) return;
    if (!state.duration) { host.innerHTML = ''; return; }
    host.innerHTML = Array.from({length:FRAME_COUNT}, (_, index) => {
      const ms = frameTime(index);
      return `<button class="frame-cell loading" data-frame-seek="${ms}" title="跳到 ${formatTime(ms)}">
        <canvas width="160" height="90"></canvas>
        <span>${formatTime(ms).slice(0,5)}</span>
      </button>`;
    }).join('');
    state.frameIndex = -1;
    state.frameToken++;
  }

  function paintFrameCell(cell, video) {
    if (!cell || !video.videoWidth) return false;
    const canvas = cell.querySelector('canvas');
    if (!canvas) return false;
    const ctx = canvas.getContext('2d');
    const scale = Math.min(canvas.width/video.videoWidth, canvas.height/video.videoHeight);
    const width = video.videoWidth*scale, height = video.videoHeight*scale;
    ctx.fillStyle = '#0e141b';
    ctx.fillRect(0,0,canvas.width,canvas.height);
    ctx.drawImage(video,(canvas.width-width)/2,(canvas.height-height)/2,width,height);
    cell.classList.remove('loading');
    return true;
  }

  function seekFramePreview(video, time) {
    return new Promise(resolve => {
      let done = false;
      const finish = ok => {
        if (done) return;
        done = true;
        clearTimeout(timer);
        video.removeEventListener('seeked', onSeek);
        video.removeEventListener('error', onError);
        resolve(ok);
      };
      const onSeek = () => finish(true);
      const onError = () => finish(false);
      const timer = setTimeout(() => finish(false), 2500);
      video.addEventListener('seeked', onSeek);
      video.addEventListener('error', onError);
      try { video.currentTime = time; } catch (error) { finish(false); }
    });
  }

  function scheduleFrameStrip() {
    if (!state.frameStripOn) return;
    const key = videoKey();
    if (state.frameBuiltFor === key) return;
    state.frameBuiltFor = key;
    buildFrameStrip().catch(() => {});
  }

  function loadPreviewVideo(source) {
    return new Promise(resolve => {
      const preview = document.createElement('video');
      preview.preload = 'auto';
      preview.muted = true;
      preview.playsInline = true;
      const timer = setTimeout(() => resolve(null), 2500);
      preview.addEventListener('loadeddata', () => { clearTimeout(timer); resolve(preview); }, {once:true});
      preview.addEventListener('error', () => { clearTimeout(timer); resolve(null); }, {once:true});
      preview.src = source;
      preview.load();
    });
  }

  function toggleFrameStrip() {
    state.frameStripOn = !state.frameStripOn;
    const button = $('#frame-button');
    if (button) {
      button.setAttribute('aria-pressed', String(state.frameStripOn));
      button.textContent = state.frameStripOn ? '生成中…' : '关键帧';
    }
    if (!state.frameStripOn) {
      const host = $('#frame-strip');
      if (host) host.innerHTML = '';
      return;
    }
    state.frameBuiltFor = null;
    buildFrameStrip()
      .catch(() => {})
      .finally(() => { if (button) button.textContent = state.frameStripOn ? '收起关键帧' : '关键帧'; });
  }

  async function buildFrameStrip() {
    const host = $('#frame-strip');
    if (!host || !state.duration) return;
    renderFrameStrip();
    const token = state.frameToken;
    const total = state.duration / 1000;
    const source = state.mediaLoad?.current?.source;
    let preview = source ? await loadPreviewVideo(source) : null;
    let video = preview;
    let restore = null;
    if (!video) {
      const main = $('#video');
      if (!main || !main.readyState) return;
      video = main;
      restore = { time: main.currentTime, paused: main.paused };
      if (!restore.paused) main.pause();
    }
    for (let index = 0; index < FRAME_COUNT; index++) {
      if (token !== state.frameToken || state.view !== 'work') break;
      const ms = frameTime(index);
      const cell = host.querySelector(`[data-frame-seek="${ms}"]`);
      const ok = await seekFramePreview(video, Math.max(0, Math.min((video.duration || total) - 0.05, ms/1000)));
      if (token !== state.frameToken) break;
      if (ok) paintFrameCell(cell, video);
    }
    host.querySelectorAll('.frame-cell.loading').forEach(cell => cell.classList.remove('loading'));
    if (restore) {
      try { video.currentTime = Math.min(restore.time, total); } catch (error) { /* 忽略 */ }
      if (!restore.paused) video.play().catch(() => {});
      updatePlayback();
    } else if (preview) {
      preview.removeAttribute('src');
      preview.load();
    }
  }
  function mediaCandidates(row) {
    const reference = videoReference(row);
    return resolveMediaCandidates({reference,binding:state.bindings[videoKey(row)],embedded:state.workbook.media.includes(reference) ? embeddedUrl(reference) : ''});
  }

  function setMedia(force = false) {
    const key = videoKey();
    const binding = state.bindings[key];
    const reference = videoReference();
    const video = $('#video');
    video.pause();
    $('#media-name').textContent = reference.split(/[\\/]/).pop() || '待绑定视频';
    const sameSource = state.mediaLoad?.key === key && state.mediaLoad.binding === binding;
    if (!force && sameSource) {
      state.mediaLoad.pendingSeek = true;
      if (!video.error) handleMediaReady();
      return;
    }
    const candidates = mediaCandidates(state.row);
    if (state.mediaLoad?.key === key && state.mediaLoad.binding !== binding) state.videoDurations.delete(key);
    state.frameBuiltFor = null;
    state.frameToken++;
    state.mediaLoad = {key,binding,current:null,remaining:candidates.slice(1),pendingSeek:false};
    if (candidates.length) loadMediaCandidate(candidates[0]);
    else {
      state.duration = 0;
      video.removeAttribute('src');
      video.load();
      showMediaMessage('当前视频需要绑定本地文件。请选择与原表视频对应的素材。');
      renderVideoFacts();
      renderTimeline();
      updatePlayback();
      updateStatus();
    }
    const assets = state.workbook.media;
    $('#media-binding').innerHTML = `${assets.length ? `<label>从工作簿绑定内嵌媒体<select id="embedded-media"><option value="">请选择对应媒体</option>${assets.map(name => `<option value="${escapeHtml(name)}">${escapeHtml(name)}</option>`).join('')}</select></label>` : '<details class="media-help"><summary>本地视频播放说明</summary><p>点击“绑定本地视频”选择对应文件。配套试标视频优先使用离线素材。</p></details>'}${state.workbook.ole.length ? `<div class="unavailable">检测到 ${state.workbook.ole.length} 个 OLE 对象，可绑定对应本地视频播放。</div>` : ''}`;
  }

  function embeddedUrl(path) {
    if (!state.urls.has(path)) state.urls.set(path,URL.createObjectURL(new Blob([state.workbook.parts[path]],{ type:/\.webm$/i.test(path) ? 'video/webm' : 'video/mp4' })));
    return state.urls.get(path);
  }

  function openRow(row, {saved = false, focus = false, review = false, at = null} = {}) {
    row = Number(row);
    if (!taskRows().includes(row) || state.row && !saved && !saveDraft()) return false;
    state.row = row;
    state.resumeSeek = at === null ? null : Number(at);
    state.loop = false;
    state.errors = [];
    state.focusedField = null;
    showView('work');
    setMedia();
    state.scrollRow = true;
    renderWorkHeader();
    renderEditor();
    renderTimeline();
    const timeline = $('#timeline');
    const clip = timeline.querySelector('.clip.selected');
    if (clip) {
      const item = clip.getBoundingClientRect();
      const bounds = timeline.getBoundingClientRect();
      if (item.top < bounds.top) timeline.scrollTop += item.top - bounds.top;
      if (item.bottom > bounds.bottom) timeline.scrollTop += item.bottom - bounds.bottom;
      if (item.left < bounds.left) timeline.scrollLeft += item.left - bounds.left;
      if (item.right > bounds.right) timeline.scrollLeft += item.right - bounds.right;
    }
    updateStatus();
    if ($('#insp-body')) $('#insp-body').scrollTop = 0;
    if (review) showRowIssues(validateRow());
    else if (focus && !qc) focusEditorField(firstEmptyContentRole(row));
    $('#tag-system-menu').hidden = true;
    saveResume(at ?? rowRange().start ?? 0);
    live?.moved();
    return true;
  }

  function relevantRows() {
    return videoRows().filter((row) => rowRange(row).start !== null && rowRange(row).end !== null);
  }

  function renderTimeline() {
    if (!state.row) return;
    const layout = trackLayout();
    const groups = layout.tracks.map(()=>[]);
    (layout.tracks.length ? relevantRows() : []).sort((a,b)=>rowRange(a).start-rowRange(b).start).forEach(row=>{
      const index = layout.tracks.indexOf(assignedTrack(row,layout));
      groups[index].push(row);
    });
    const levels = new Map();
    const stackCounts = groups.map(rows=>{
      const packed = [[]];
      rows.forEach(row=>{
        const range = rowRange(row);
        let level = packed.findIndex(items=>items.every(item=>rowRange(item).end <= range.start || rowRange(item).start >= range.end));
        if (level < 0) { level=packed.length; packed.push([]); }
        packed[level].push(row); levels.set(row,level);
      });
      return packed.length;
    });
    const order = new Map(videoRows().sort((a,b)=>a-b).map((row,index) => [row,index+1]));
    const ruler = `<div class="ruler"><span class="track-label">时间 / 秒</span><div class="track-lane" data-timeline-seek tabindex="0" role="slider" aria-label="时间轴播放位置" aria-valuemin="0" aria-valuemax="${state.duration}" aria-valuenow="0">${Array.from({length:7},(_,index) => `<span style="left:${index/6*100}%">${(state.duration*index/6000).toFixed(2)}</span>`).join('')}</div></div>`;
    $('#timeline').innerHTML = ruler + groups.map((rows,index) => `<div class="track" style="--stack-count:${stackCounts[index]}"><span class="track-label" title="${escapeHtml(trackName(layout.tracks[index]))}">${escapeHtml(trackName(layout.tracks[index]))}</span><div class="track-lane" data-timeline-seek>${rows.map((row) => {
      const range = rowRange(row); const left = Math.max(0,Math.min(99,range.start/(state.duration || 1)*100)); const width = Math.max(.5,Math.min(100-left,(range.end-range.start)/(state.duration || 1)*100));
      const subject = valueOf('eventName',row) || valueOf('question',row) || valueOf('description',row);
      const label = `${order.get(row) || ''} ${subject || typeOf(row)}`;
      const title = `${label} · ${typeOf(row)} · ${(range.start/1000).toFixed(2)}–${(range.end/1000).toFixed(2)} 秒`;
      return `<div class="clip ${row === state.row ? 'selected' : ''}" style="left:${left}%;width:${width}%;--clip-level:${levels.get(row) || 0}" data-row="${row}" data-record-type="${typeOf(row)}" ${width < 4 ? 'data-compact' : ''} title="${escapeHtml(title)}" tabindex="0" role="button" aria-label="第${row}行片段"><span class="handle start" data-edge="start" data-drag-row="${row}"></span><span class="clip-label">${escapeHtml(label)}</span><span class="handle end" data-edge="end" data-drag-row="${row}"></span></div>`;
    }).join('')}<div class="playhead"></div></div></div>`).join('');
    if (!layout.tracks.length) $('#timeline').innerHTML += '<p class="muted">当前没有轨道，点击“添加轨道”继续。可使用上方条目切换来编辑已有标注。</p>';
    else if (!relevantRows().length) $('#timeline').innerHTML += '<p class="muted">原表未提供完整时间范围；可在已有起止时间列中填写。</p>';
    const timeline = $('#timeline');
    if (!timeline.querySelector('.tl-scroll')) {
      const wrap = document.createElement('div'); wrap.className = 'tl-scroll';
      [...timeline.childNodes].forEach(node => { if (!(node.nodeType === 1 && node.tagName === 'P')) wrap.appendChild(node); });
      timeline.prepend(wrap);
    }
    timeline.style.setProperty('--tl-zoom', String(state.zoom || 1));
    updatePlayback();
  }

  function updateStatus() {
    updateRecordSaveStatus();
    const range = rowRange();
    const playback = playbackRange();
    const status = $('#selection-status');
    if (status) status.textContent = `${addedRecord() ? '新增' : '原表'}第 ${state.row} 行${range.start !== null && range.end !== null ? ` · ${(range.start/1000).toFixed(2)}–${(range.end/1000).toFixed(2)} 秒` : typeOf(state.row) === TYPE_NAMES[0] && descriptionScope() === '整段' ? ' · 整段描述' : ' · 未设置完整片段'}${state.coords ? ' · ' + state.coords : ''}`;
    const validation = $('#validation-count');
    if (validation) {
      validation.textContent = state.errors.length ? `⚠ ${state.errors.length} 项待修复` : '检查本条';
      validation.classList.toggle('has-errors',!!state.errors.length);
    }
    const badge = $('#stage-badge');
    if (badge) badge.textContent = state.row ? `${annotationTypeLabel(state.row)} · ${rowTimeLabel(state.row)}` : '';
    const loop = $('#loop-button');
    if (loop) {
      loop.disabled = playback.end-playback.start < 100;
      loop.classList.toggle('active',state.loop);
      loop.setAttribute('aria-pressed',String(state.loop));
      loop.textContent = range.start === null || range.end === null ? '整段循环' : '片段循环';
    }
  }

  function pushUndo(entry) {
    if (!state.undo) { state.undo = []; state.redo = []; }
    state.undo.push(entry);
    if (state.undo.length > 80) state.undo.shift();
    state.redo.length = 0;
  }

  function applyUndo(entry, side) {
    if (!taskRows().includes(entry.row)) return;
    if (state.row !== entry.row && !openRow(entry.row,{saved:true})) return;
    state.undoLock = true;
    try { setField(entry.role, entry[side], true); }
    finally { state.undoLock = false; }
    renderEditor();
    updateStatus();
    renderTimeline();
    renderTagSummary();
  }

  function undoStep() {
    const entry = state.undo?.pop();
    if (!entry) { toast('没有可撤销的操作。'); return; }
    state.redo.push(entry);
    applyUndo(entry,'before');
  }

  function redoStep() {
    const entry = state.redo?.pop();
    if (!entry) { toast('没有可重做的操作。'); return; }
    state.undo.push(entry);
    applyUndo(entry,'after');
  }

  function setField(role,value,quiet = false) {
    const address = fieldAddress(role);
    if (!address || cellReadOnly(address) || String(valueOf(role)) === String(value)) return false;
    const undoBefore = String(valueOf(role));
    const newRecord = addedRecord();
    const timeField = ['start','end'].includes(role);
    if (newRecord) {
      newRecord.cells[state.config.fields[role]] = {value:String(value),type:timeField && value !== '' && Number.isFinite(Number(value)) ? 'n' : 'inlineStr'};
    } else {
      const cell = dataSheet().cells.get(address);
      const original = cell?.value || '';
      const isNumeric = timeField && !String(original).includes(':') && String(value).trim() !== '' && Number.isFinite(Number(value));
      const key = patchKey(dataSheet(),address);
      if (String(value) === String(original) || isNumeric && cell?.type !== 's' && Number(value) === Number(original) && String(original).trim() !== '') delete state.patches[key];
      else state.patches[key] = {sheet:state.config.sheet,path:dataSheet().path,address,value:String(value),type:isNumeric ? 'n' : 'inlineStr',original:String(original),role};
    }
    if (!state.undoLock) pushUndo({row:state.row,role,before:undoBefore,after:String(value)});
    if (quiet) return true;
    delete state.completed[rowKey()];
    delete state.videoCompleted[videoKey()];
    const field = fieldControl(role)?.closest('.excel-field');
    if (field) {
      const changed = !!newRecord || !!state.patches[patchKey(dataSheet(),address)];
      field.classList.toggle('changed',changed);
      field.querySelector('.badge-changed').hidden = !changed;
    }
    renderRecordActions();
    const heading = $('#task-heading');
    if (heading.textContent.endsWith(' · 已完成')) heading.textContent = heading.textContent.replace(' · 已完成','');
    scheduleSave();
    return true;
  }

  function validateRow(row = state.row) {
    const issues = [];
    const add = (role,message) => issues.push({ role,message,row });
    const type = typeOf(row);
    const required = type === TYPE_NAMES[0] ? ['description'] : type === TYPE_NAMES[1] ? ['question'] : ['eventName','eventDescription','category'];
    if (type === TYPE_NAMES[1] && (!state.config.fields.answerability || ANSWERABILITY.indexOf(valueOf('answerability',row)) < 2)) required.push('answer');
    for (const role of required) if (!state.config.fields[role]) add(role,`未映射${LABELS[role]}列`); else if (!String(valueOf(role,row)).trim()) add(role,`${LABELS[role]}未填写`);
    const range = rowRange(row);
    if (type === TYPE_NAMES[0] && descriptionScope(row) === '分段' && (range.start === null || range.end === null)) add('start','分段描述必须有完整起止时间');
    if (type === TYPE_NAMES[1] && state.config.fields.answerability && !ANSWERABILITY.includes(valueOf('answerability',row))) add('answerability','请选择可回答性');
    if (type === TYPE_NAMES[2] && (range.start === null || range.end === null)) add('start','事件必须有完整起止时间，请映射并填写原表时间列');
    if (valueOf('start',row) !== '' || valueOf('end',row) !== '') {
      if (range.start === null || range.end === null || range.start < 0 || range.end <= range.start) add('end','起止时间无效');
      else if (range.end-range.start < 100) add('end','片段最短为0.1秒');
      else if (range.end > (state.videoDurations.get(videoKey(row)) ?? Infinity)) add('end','终点超出当前视频时长');
    }
    return issues;
  }

  function showDrawer(kind, query = '') {
    state.drawer = kind; $('#drawer').hidden = false;
    const header = `<div class="drawer-header"><h2>${{rules:'标注规则',index:'词条索引',source:'原表字段',validation:'本条校验'}[kind]}</h2><button data-action="close-drawer">关闭</button></div>`;
    let content = '';
    if (kind === 'rules') {
      const rows = auxiliaryRows('rules');
      const fallbackRules = `<details class="rule-card" open><summary>V01 · 视频描述规范</summary><p>仅描述画面可见与声音可听的客观事实，不主观揣测人物心理动机。</p></details><details class="rule-card"><summary>V02 · 起止切点规范</summary><p>分段描述与事件起止秒数紧贴动作起止帧（误差 ≤ 0.3s）；整段描述免填时间。</p></details><details class="rule-card"><summary>V03 · 视频问答规范</summary><p>结合画面或声音证据简洁作答，无法从视频得出答案时如实勾选对应“可回答性”。</p></details>`;
      content = `${valueOf('rule') ? `<div class="rule-card"><strong>📌 本条特殊要求</strong><p class="rule-row-note">${escapeHtml(valueOf('rule'))}</p></div>` : ''}<p class="muted">来源：${escapeHtml(state.config.rules || '工作台标准视频标注规范')} · 快捷键 R 随时开关</p>${rows.slice(1).map((row,index) => `<details class="rule-card" ${index === 0 ? 'open' : ''}><summary>${escapeHtml(row[0]?.value || `规则${index+1}`)} · ${escapeHtml(row[1]?.value || '')}</summary>${row.map((cell,col) => `<p><strong>${escapeHtml(rows[0]?.[col]?.value || cell.address)}</strong><br>${escapeHtml(cell.value)}</p>`).join('')}</details>`).join('') || fallbackRules}`;
    }
    if (kind === 'index') {
      const rows = auxiliaryRows('index').slice(1).filter((row) => row.some((cell) => cell.value.includes(query)));
      content = `<p class="muted">来源：${escapeHtml(state.config.index || '未指定索引表')} · 点击插入当前标注内容，新增或编辑后随 Excel 导出</p><div class="index-entry-actions"><button class="tiny primary" type="button" data-action="new-sheet-term">＋ 新增索引词条</button></div><input class="drawer-search" id="index-search" placeholder="搜索词条" value="${escapeHtml(query)}">${rows.map((row) => {
        const rNum = Number(row[0]?.address?.match(/\d+$/)?.[0] || 0);
        return `<div class="index-entry"><h4>${escapeHtml(row[0]?.value)}</h4><p>${escapeHtml(row[1]?.value || '')}</p><p class="muted">${escapeHtml(row[2]?.value || '')}</p><div class="index-entry-actions"><button class="tiny" data-insert="${escapeHtml(row[1]?.value || row[0]?.value || '')}">插入标准说法</button>${rNum ? `<button class="tiny ghost" type="button" data-sheet-term-edit="${rNum}">✎ 编辑</button>` : ''}</div></div>`;
      }).join('') || '<p>暂无匹配词条。</p>'}`;
    }
    if (kind === 'source') content = `<p class="muted">${escapeHtml(state.config.sheet)} · 第${state.row}行。未映射列只读，不改变原表内容。</p>${headerColumns().map((column) => `<div class="rule-card"><strong>${column.column}${state.row} · ${escapeHtml(column.label)}</strong><p>${escapeHtml(cellValue(dataSheet(),`${column.column}${state.row}`)) || '（空）'}${dataSheet().cells.get(`${column.column}${state.row}`)?.formula ? '（公式，只读）' : ''}</p></div>`).join('')}`;
    if (kind === 'validation') content = state.errors.length ? state.errors.map((issue) => `<button class="validation-item" data-error-role="${issue.role}">⚠ ${escapeHtml(issue.message)}<small>第${issue.row}行 · ${LABELS[issue.role]}</small></button>`).join('') : '<p class="success">✓ 本条确定性校验通过。业务语义仍按规则人工判断。</p>';
    $('#drawer').innerHTML = header + content;
  }

  function completeRow() {
    if (qc) { qc.saveOnly(); return false; }
    const errors = validateRow();
    showRowIssues(errors);
    if (errors.length) return false;
    const key = rowKey();
    const wasSaved = !!state.completed[key];
    const wasChecked = !!state.checkedRows[key];
    const address = fieldAddress('status');
    const patch = address && patchKey(dataSheet(),address);
    const previousPatch = state.patches[patch];
    const record = addedRecord();
    const column = state.config.fields.status;
    const previousCell = record?.cells[column];
    const statusChanged = setField('status','已标注',true);
    state.completed[key] = true;
    delete state.checkedRows[key];
    if (!saveDraft()) {
      if (!wasSaved) delete state.completed[key];
      if (wasChecked) state.checkedRows[key] = true;
      if (statusChanged && record) {
        if (previousCell) record.cells[column] = previousCell;
        else delete record.cells[column];
      } else if (statusChanged) {
        if (previousPatch) state.patches[patch] = previousPatch;
        else delete state.patches[patch];
      }
      return false;
    }
    if (window.FramewordsIO.isFlagged(state.workbook.hash,key)) window.FramewordsIO.toggleFlag(state.workbook.hash,key);
    syncFlagButton();
    renderRecordActions();
    renderStrip();
    return true;
  }

  function saveAndAdvance() {
    if (qc) { qc.submit(); return; }
    if (!completeRow()) return;
    const next = pendingQueue.next();
    if (next !== undefined) {
      openRow(next,{saved:true,focus:true});
      toast(`已保存，进入原表第 ${next} 行。`);
      return;
    }
    const flags = window.FramewordsIO.readFlags(state.workbook.hash);
    if (taskRows().some(row => !state.completed[rowKey(row)] || flags[rowKey(row)])) {
      state.filter = '存疑';
      state.listQuery = '';
      showList();
      toast('其余条目已保存，请处理存疑清单。');
      return;
    }
    showView('preview');
    renderPreview();
    toast('全部条目已保存，可以导出 Excel。');
  }

  function renderPreview() { board.render(); }

  function appendWorksheetRows(xml, records, sheet) {
    const prefix = xml.match(/<([\w]+:)worksheet\b/)?.[1] || '';
    const rows = records.sort((a,b)=>a.row-b.row).map(record=>{
      const cells = Object.entries(record.cells).sort(([a],[b])=>columnNumber(a)-columnNumber(b)).map(([column,cell])=>{
        const source = nodes(sheet.doc,'c').find(node=>node.getAttribute('r') === `${column}${record.styleRow}`);
        const style = source?.getAttribute('s');
        const body = cell.type === 'n' ? `<${prefix}v>${escapeXml(cell.value)}</${prefix}v>` : `<${prefix}is><${prefix}t xml:space="preserve">${escapeXml(cell.value)}</${prefix}t></${prefix}is>`;
        return `<${prefix}c r="${column}${record.row}" t="${cell.type}"${style ? ` s="${style}"`:''}>${body}</${prefix}c>`;
      }).join('');
      return `<${prefix}row r="${record.row}">${cells}</${prefix}row>`;
    }).join('');
    xml = xml.replace(new RegExp(`</${prefix}sheetData>`),()=>`${rows}</${prefix}sheetData>`);
    const lastRow = Math.max(...records.map(record=>record.row));
    const maxColumn = Math.max(...[...sheet.cells.keys()].map(address=>columnNumber(address.match(/[A-Z]+/)[0])),...records.flatMap(record=>Object.keys(record.cells).map(columnNumber)));
    let column = ''; for (let remaining=maxColumn;remaining>0;remaining=Math.floor((remaining-1)/26)) column=String.fromCharCode(65+(remaining-1)%26)+column;
    const dimension = xml.match(/<(?:[\w]+:)?dimension\b[^>]*\bref="([^"]+)"[^>]*\/?\s*>/);
    if (dimension) { const first = dimension[1].split(':')[0]; xml=xml.replace(dimension[0],()=>dimension[0].replace(dimension[1],`${first}:${column}${lastRow}`)); }
    return xml;
  }

  function extendDataRanges(parts, sheet, records) {
    const lastRow = Math.max(...records.map(record=>record.row));
    const lastOriginal = Math.max(...sheet.populatedRows);
    const extend = (xml) => xml.replace(/(<(?:[\w]+:)?(?:table|autoFilter)\b[^>]*\bref=")([A-Z]+\d+):([A-Z]+)(\d+)(")/g,(whole,opening,first,column,end,closing)=>Number(end) === lastOriginal ? `${opening}${first}:${column}${lastRow}${closing}` : whole);
    parts[sheet.path] = fflate.strToU8(extend(fflate.strFromU8(parts[sheet.path])));
    for (const relation of readRelationships(parts,relationsPath(sheet.path)).values()) {
      if (!relation.type.endsWith('/table')) continue;
      const path = sourcePath(sheet.path,relation.target);
      const xml = fflate.strFromU8(parts[path]);
      if (nodes(parseXml(xml),'table').some(node=>Number(node.getAttribute('totalsRowCount')) > 0)) throw new Error('带汇总行的Excel表格暂不支持自动追加，请先转为普通数据区域');
      parts[path] = fflate.strToU8(extend(xml));
    }
  }

  // Patch only the target cell XML, preserving every other package entry and untouched cell text.
  function patchCellXml(xml, patch) {
    const address = patch.address;
    const expression = new RegExp(`(<((?:[\\w]+:)?c)\\b(?=[^>]*\\br=["']${address}["'])[^>]*?)(?:\\s*\\/>|>[\\s\\S]*?<\\/\\2>)`);
    const match = xml.match(expression);
    const prefix = match ? match[2].includes(':') ? match[2].split(':')[0]+':' : '' : (xml.match(/<([\w]+:)row\b/)?.[1] || '');
    const content = patch.type === 'n' ? `<${prefix}v>${escapeXml(patch.value)}</${prefix}v>` : `<${prefix}is><${prefix}t xml:space="preserve">${escapeXml(patch.value)}</${prefix}t></${prefix}is>`;
    if (match) {
      const opening = match[1].replace(/\s+t\s*=\s*["'][^"']*["']/,'');
      return xml.replace(expression,() => `${opening} t="${patch.type}">${content}</${match[2]}>`);
    }
    const rowNumber = address.match(/\d+/)[0];
    const rowExpression = new RegExp(`(<((?:[\\w]+:)?row)\\b(?=[^>]*\\br=["']${rowNumber}["'])[^>]*>)([\\s\\S]*?)(<\\/\\2>)`);
    const row = xml.match(rowExpression);
    if (!row) throw new Error(`找不到原始行 ${rowNumber}，未写入`);
    const newCell = `<${prefix}c r="${address}" t="${patch.type}">${content}</${prefix}c>`;
    const next = [...row[3].matchAll(/<(?:[\w]+:)?c\b[^>]*\br=["']([A-Z]+)\d+["']/g)].find((cell) => columnNumber(cell[1]) > columnNumber(address.match(/[A-Z]+/)[0]));
    const inner = next ? row[3].slice(0,next.index)+newCell+row[3].slice(next.index) : row[3]+newCell;
    return xml.replace(rowExpression,() => row[1]+inner+row[4]);
  }

  function findExportIssues() {
    const out = [];
    const flags = window.FramewordsIO.readFlags(state.workbook.hash);
    for (const row of taskRows()) {
      const errors = validateRow(row);
      if (errors.length) { out.push({row, errors, role:errors[0].role, message:errors[0].message}); continue; }
      const flag = flags[rowKey(row)];
      if (state.completed[rowKey(row)] && !flag) continue;
      const patch = Object.values(state.patches).find(item=>item.path === dataSheet().path && Number(item.address.match(/\d+$/)[0]) === row);
      const role = patch?.role || (typeOf(row) === TYPE_NAMES[0] ? 'description' : typeOf(row) === TYPE_NAMES[1] ? 'answer' : 'eventName');
      out.push({row, errors:[], role, flagged:!!flag, message:flag ? flag.reason || '存疑标注，请核对后重新保存。' : '内容尚未保存，请确认后点击右下角“保存”'});
    }
    return out;
  }
  function issueRowLabel(row) { return `${valueOf('id',row) || '视频'} · ${typeOf(row)}`; }
  function showExportIssues(title, issues, exportCompleted) {
    if (!issues.length) return;
    const invalid = issues.filter(issue=>issue.errors.length).length;
    const flagged = issues.filter(issue=>issue.flagged).length;
    const unsaved = issues.length-invalid-flagged;
    window.FramewordsIssues.show({
      title:`${title}（${issues.length} 条）`,
      intro:`${[invalid ? `${invalid} 条有必填项或格式问题` : '', flagged ? `${flagged} 条存疑` : '', unsaved ? `${unsaved} 条待确认` : ''].filter(Boolean).join('，')}。点“定位”跳到对应条目和字段，改好后点“保存并下一条”。`,
      items:issues.map(issue=>({ title:`第${issue.row}行 · ${issueRowLabel(issue.row)}`, badge:issue.errors.length ? '待修改' : issue.flagged ? '存疑' : '待确认', detail:issue.errors.length ? issue.errors.map(error=>`${LABELS[error.role] || '内容'}：${error.message}`).join('；') : issue.message, locate:()=>locateExportIssue(issue) })),
      fixes:[
        { text:'定位第一条', primary:true, run:()=>locateExportIssue(issues[0]) },
        ...(exportCompleted ? [exportCompleted] : [])
      ]
    });
  }
  // 在指定行写入字段，不改变该行“已保存”和整组“已完成”状态（用于批量整理标签）。
  function setFieldAt(role,row,value) {
    const keep = { row:state.row, completed:{...state.completed}, group:{...state.videoCompleted} };
    state.row = row; setField(role,value); state.row = keep.row;
    state.completed = keep.completed; state.videoCompleted = keep.group;
    if (state.row && state.view === 'work') renderWorkHeader();
  }
  function needMapping(title,detail) {
    window.FramewordsIssues.show({ title, intro:detail, fixes:[{ text:'去调整映射', primary:true, run:()=>{ showView('mapping'); renderMapping(); } }] });
  }


  function locateExportIssue(issue) {
    if (!openRow(issue.row)) return;
    showRowIssues(issue.errors,false);
    const address = fieldAddress(issue.role);
    const label = LABELS[issue.role] || '标注内容';
    toast(`请处理「${state.config.sheet}」${address || '字段映射'} · ${label}：${issue.message}。`,{guidance:true,duration:8000});
    requestAnimationFrame(()=>{
      if (state.view !== 'work' || state.row !== issue.row) return;
      const target = focusEditorField(issue.role);
      target.classList.add('export-field-attention');
      target.addEventListener('input',()=>target.classList.remove('export-field-attention'),{once:true});
    });
  }

  function exportWorkbook() {
    if (Object.keys(state.workbook.parts).some((name) => name.startsWith('_xmlsignatures/'))) { toast('此工作簿带数字签名，当前原型不修改签名文件。'); return; }
    try {
      const issues = findExportIssues();
      if (issues.length) { showExportIssues('请先处理以下标注', issues); return; }
      const parts = buildExportParts();
      const bytes = fflate.zipSync(parts,{ level:1 });
      const url = URL.createObjectURL(new Blob([bytes],{ type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      const anchor = document.createElement('a'); anchor.href = url; anchor.download = state.workbook.fileName.replace(/\.xlsx$/i,'')+'_标注结果.xlsx'; anchor.click();
      setTimeout(() => URL.revokeObjectURL(url),30000);
      toast('Excel 已生成，可在浏览器下载列表查看。');
    } catch (error) { toast(`导出失败：${error.message}`); }
  }

  function buildExportParts(extraPatches = []) {
    const patches = [...Object.values(state.patches), ...extraPatches];
    const parts = { ...state.workbook.parts };
    const paths = [...new Set([...patches.map(patch=>patch.path),...state.addedRows.map(record=>record.path),...state.deletedRows.map(record=>record.path)])];
    for (const path of paths) {
      let xml = fflate.strFromU8(parts[path]);
      patches.filter((patch) => patch.path === path).forEach((patch) => { xml = patchCellXml(xml,patch); });
      const deleted = state.deletedRows.filter(record=>record.path === path);
      if (deleted.length) {
        const document = parseXml(xml);
        const rowNumbers = new Set(deleted.map(record=>String(record.row)));
        for (const row of document.getElementsByTagNameNS('*','row')) {
          if (rowNumbers.has(row.getAttribute('r'))) row.replaceChildren();
        }
        xml = new XMLSerializer().serializeToString(document);
      }
      const appended = state.addedRows.filter(record=>record.path === path);
      const sheet = state.workbook.sheets.find(sheet=>sheet.path === path);
      if (appended.length) xml = appendWorksheetRows(xml,appended,sheet);
      parseXml(xml); parts[path] = fflate.strToU8(xml);
      if (appended.length) extendDataRanges(parts,sheet,appended);
    }
    applyDropdowns(parts);
    exportTermEdits(parts);
    tagSystem.exportSheet(parts);
    return parts;
  }

  function seekTo(ms) {
    const video = $('#video');
    if (!video.getAttribute('src')) return;
    const seconds = Math.max(0,Math.min(state.duration,ms)/1000);
    clearTimeout(state.seekTimer);
    if (video.currentTime !== seconds) {
      video.currentTime = seconds;
      state.seekTimer = setTimeout(() => {
        if (!video.seeking && Math.abs(video.currentTime - seconds) < 0.15) return;
        video.pause();
        state.loop = false;
        state.seekWarning = true;
        showMediaMessage('视频定位超时，可重试或绑定本地视频。');
        updateStatus();
      }, 5000);
    }
    updatePlayback();
  }
  function updatePlayback() {
    const video = $('#video');
    const range = state.row ? playbackRange() : {start:null,end:null};
    let ms = Math.round(video.currentTime*1000) || 0;
    if (!video.seeking && state.loop && range.start !== null && range.end !== null && (ms >= range.end || ms < range.start)) video.currentTime = range.start/1000;
    ms = Math.round(video.currentTime*1000) || 0;
    $('#play-time').textContent = `${formatTime(ms)} / ${formatTime(state.duration)}`;
    $('#scrubber').max = state.duration; $('#scrubber').value = ms;
    $('#play-button').textContent = video.paused ? '▶' : 'Ⅱ';
    $('#play-button').setAttribute('aria-label',video.paused ? '播放' : '暂停');
    if (state.view === 'work') document.querySelectorAll('.playhead').forEach(element => { element.style.left = `${state.duration ? ms/state.duration*100 : 0}%`; });
    $('#timeline [role="slider"]')?.setAttribute('aria-valuenow',String(ms));
    if (state.row && Math.abs(ms - (state.lastResumeMs || 0)) > 1500) { state.lastResumeMs = ms; saveResume(); }
    const frameIndex = state.duration ? Math.min(FRAME_COUNT-1, Math.floor(ms/state.duration*FRAME_COUNT)) : -1;
    if (frameIndex !== state.frameIndex) {
      state.frameIndex = frameIndex;
      const strip = $('#frame-strip');
      if (strip) [...strip.children].forEach((cell, index) => cell.classList.toggle('on', index === frameIndex));
    }
  }

  function seekTimeline(event) {
    const lane = event.target.closest('[data-timeline-seek]');
    if (!lane || event.target.closest('.clip') || !state.duration) return;
    const bounds = lane.getBoundingClientRect();
    state.loop = false;
    seekTo((event.clientX-bounds.left)/bounds.width*state.duration);
    updateStatus();
  }

  function trackPlaybackFrames() {
    const video = $('#video');
    if (!video.requestVideoFrameCallback) return;
    video.requestVideoFrameCallback(() => { updatePlayback(); trackPlaybackFrames(); });
  }

  async function togglePlay() {
    if (!$('#video').getAttribute('src')) { toast('请先绑定可播放的视频。'); return; }
    try { if ($('#video').paused) await $('#video').play(); else $('#video').pause(); }
    catch (error) { toast(`播放失败：${error.message}`); }
  }

  function insertIndex(text) {
    const type = typeOf(state.row);
    const role = state.focusedField || (type === TYPE_NAMES[0] ? 'description' : type === TYPE_NAMES[1] ? 'answer' : 'eventDescription');
    const control = fieldControl(role);
    if (!control || cellReadOnly(fieldAddress(role))) { toast('当前内容没有可写入的原表列，请先核对映射。'); return; }
    const value = String(valueOf(role));
    const start = state.focusedField ? control.selectionStart : value.length;
    const end = state.focusedField ? control.selectionEnd : value.length;
    control.value = value.slice(0,start) + text + value.slice(end);
    setField(role,control.value);
    if (state.errors.length) showRowIssues(validateRow(),false);
    if (state.drawer === 'index') $('#drawer').hidden = true;
    focusEditorField(role);
    control.setSelectionRange(start+text.length,start+text.length);
  }

  function setDuration(seconds) {
    if (typeOf(state.row) === TYPE_NAMES[0] && descriptionScope() === '整段') { toast('整段描述不需要时长。'); return; }
    if (!fieldAddress('start') || !fieldAddress('end')) { toast('原表没有完整的时间列。'); return; }
    const video = $('#video');
    const range = rowRange();
    const base = range.start !== null && range.start >= 0 ? range.start : Math.round((video.currentTime || 0) * 1000);
    let start = base;
    let end = base + seconds * 1000;
    if (state.duration && end > state.duration) { end = state.duration; start = Math.max(0, end - seconds * 1000); }
    setField('start', (start/1000).toFixed(2));
    setField('end', (end/1000).toFixed(2));
    const startInput = fieldControl('start'); if (startInput) startInput.value = (start/1000).toFixed(2);
    const endInput = fieldControl('end'); if (endInput) endInput.value = (end/1000).toFixed(2);
    if (state.errors.length) showRowIssues(validateRow(), false);
    renderTimeline(); updateStatus();
  }

  function firstEmptyContentRole(row = state.row) {
    const type = typeOf(row);
    const roles = type === TYPE_NAMES[0] ? ['description']
      : type === TYPE_NAMES[1] ? ['question','answer']
      : ['eventName','eventDescription'];
    return roles.find(role => fieldAddress(role) && !String(valueOf(role,row)).trim()) || roles[0];
  }

  function syncTimeFormatHints() {
    const range = rowRange();
    for (const role of ['start','end']) {
      const badge = document.querySelector(`[data-time-fmt="${role}"]`);
      if (badge) badge.textContent = range[role] !== null ? formatTime(range[role]) : '';
    }
  }

  function setRangeEndpoint(role) {
    if (typeOf(state.row) === TYPE_NAMES[0] && descriptionScope() === '整段') { toast('整段描述不需要设置时间边界。'); return; }
    if (!fieldAddress(role) || cellReadOnly(fieldAddress(role))) { toast(`原表的${LABELS[role]}列不可编辑。`); return; }
    if (!state.duration) { toast('请先加载视频，再使用播放位置。'); return; }
    const video = $('#video');
    // 设起点时保持当前播放状态不中断，设终点时自动暂停方便紧接着打字
    if (role === 'end' && !video.paused) video.pause();
    state.loop = false;
    const value = String(Number(video.currentTime.toFixed(6)));
    setField(role,value);
    const control = fieldControl(role);
    if (control) control.value = value;
    syncTimeFormatHints();
    if (state.errors.length) showRowIssues(validateRow(),false);
    renderTimeline();
    updateStatus();
  }

  function stepPlayback(delta) {
    if (!state.duration) return;
    state.loop = false;
    seekTo($('#video').currentTime*1000+delta);
    updateStatus();
  }

  async function stepFrame(direction) {
    const video = $('#video');
    const source = video.currentSrc;
    if (!source || !state.duration) return;
    video.pause();
    state.loop = false;
    const frames = window.FramewordsVideoFrames;
    if (state.frameTable?.source !== source) {
      state.frameTable?.controller.abort();
      const controller = new AbortController();
      const bundledFps = BUNDLED_MEDIA.find(item => item.fps && localReference(item.source) === localReference(source))?.fps;
      const millisecondsPerFrame = bundledFps ? 1000 / bundledFps : 40;
      const localSample = /^file:/.test(source) && (bundledFps || /\/(?:bunny_proxy|bunny_trailer_33s|rabbit_scene_8s)\.mp4$/i.test(source))
        && state.mediaLoad?.current?.label === '配套离线视频';
      const pending = localSample
        ? Promise.resolve(Array.from({length:Math.ceil(state.duration / millisecondsPerFrame)}, (_,i) => i * millisecondsPerFrame))
        : frames.readFrameTimes(source, controller.signal);
      state.frameTable = { source, controller, pending };
    }
    const table = state.frameTable;
    const times = await table.pending;
    if (state.frameTable !== table || video.currentSrc !== source || state.view !== 'work') return;
    if (!times.length) {
      if (!table.explained) { toast('此素材无法读取逐帧时间，使用 40 毫秒微调。'); table.explained = true; }
      stepPlayback(direction * 40);
      return;
    }
    const target = frames.adjacentFrame(times, video.currentTime * 1000, direction);
    if (target !== undefined) seekTo(target);
    updateStatus();
  }

  function exportVideoFormat(format, completedOnly = false) {
    const IO = window.FramewordsIO;
    if (!IO || !state.workbook) return;
    const issues = findExportIssues();
    const excluded = new Set(issues.map(issue => issue.row));
    const rows = taskRows().filter(row => !completedOnly || !excluded.has(row));
    if (issues.length && !completedOnly) {
      const count = rows.filter(row => !excluded.has(row) && (format !== 'srt' || valueOf('start',row) !== '' && valueOf('end',row) !== '')).length;
      showExportIssues('请先处理以下标注', issues, count ? {
        text: `仅导出已完成的 ${count} 条${format === 'srt' ? '分段标注' : ''}`,
        run: () => exportVideoFormat(format, true)
      } : null);
      return;
    }
    if (!rows.length) { toast('暂无已完成、可导出的标注。'); return; }
    const base = state.workbook.fileName.replace(/\.(xlsx|srt|vtt|json|jsonl|csv)$/i, '') + (completedOnly ? '_部分' : '');
    if (format === 'srt') {
      const timed = rows.filter((r) => valueOf('start', r) !== '' && valueOf('end', r) !== '');
      if (!timed.length) { toast('当前没有包含起止秒数的分段标注，无法生成 SRT 字幕。'); return; }
      const srt = timed.map((r, idx) => {
        const text = valueOf('description', r) || valueOf('eventName', r) || (valueOf('question', r) ? `问：${valueOf('question', r)} 答：${valueOf('answer', r)}` : '') || '（未填内容）';
        const tags = valueOf('tags', r) ? ` [${valueOf('tags', r)}]` : '';
        return `${idx + 1}\n${IO.formatSrtTime(valueOf('start', r))} --> ${IO.formatSrtTime(valueOf('end', r))}\n${text}${tags}\n`;
      }).join('\n');
      IO.downloadBlob(new Blob([srt], { type: 'text/plain;charset=utf-8' }), `${base}_时间轴字幕.srt`);
      toast(`已导出 ${timed.length} 条时间轴字幕 (.srt)。`);
      return;
    }
    if (format === 'json') {
      const annotator = IO.getAnnotator();
      const data = rows.map((r) => ({
        id: valueOf('id', r),
        video: videoReference(r),
        type: typeOf(r),
        scope: descriptionScope(r),
        start: valueOf('start', r) === '' ? null : Number(valueOf('start', r)),
        end: valueOf('end', r) === '' ? null : Number(valueOf('end', r)),
        description: valueOf('description', r) || undefined,
        question: valueOf('question', r) || undefined,
        answer: valueOf('answer', r) || undefined,
        answerability: valueOf('answerability', r) || undefined,
        event_name: valueOf('eventName', r) || undefined,
        event_description: valueOf('eventDescription', r) || undefined,
        category: valueOf('category', r) || undefined,
        problem_tags: splitTags(valueOf('tags', r)),
        source: valueOf('source', r) || undefined,
        annotator: annotator || undefined,
        status: state.completed[rowKey(r)] ? '已标注' : '待处理',
      }));
      IO.downloadBlob(new Blob([JSON.stringify(data, null, 2)], { type: 'application/json;charset=utf-8' }), `${base}_视频训练集.json`);
      toast(`已导出 ${data.length} 条视频标注训练集 (.json)。`);
      return;
    }
    if (format === 'csv') {
      const cols = headerColumns();
      const csvRows = [cols.map((c) => c.label || c.column)];
      for (const r of rows) csvRows.push(cols.map((c) => cellValue(dataSheet(), `${c.column}${r}`)));
      IO.downloadBlob(new Blob([IO.toCsvString(csvRows)], { type: 'text/csv;charset=utf-8' }), `${base}_标注结果.csv`);
      toast('已导出 UTF-8 CSV 表格。');
    }
  }

  function routeAction(action) {
    const actions = {
      import:() => {
        if (QC_MODE || !window.FramewordsIO) { showView('import'); renderImport(); return; }
        window.FramewordsIO.openImportModal('video', {
          currentFileName: state.workbook?.fileName || '',
          onPickFile: (file) => file ? importTaskFile(file) : $('#excel-file').click(),
          onPickMedia: () => $('#media-import-files').click(),
          onDropFiles: importDroppedFiles,
          onBindFolder: () => $('#video-folder')?.click(),
          onOpenMapping: () => { if (state.workbook) { showView('mapping'); renderMapping(); } },
          onLoadDemo: () => loadWorkbook(Uint8Array.from(atob(SAMPLE_BASE64),(char) => char.charCodeAt(0)),'视频标注示例.xlsx',true,{silent:true,restoreWork:true}),
        });
      },
      'choose-file':() => $('#excel-file').click(),
      'choose-media':() => $('#media-import-files').click(),
      demo:() => loadWorkbook(Uint8Array.from(atob(SAMPLE_BASE64),(char) => char.charCodeAt(0)),'视频标注示例.xlsx',true,{silent:true,restoreWork:true}),
      mapping:() => { showView('mapping'); renderMapping(); },
      'auto-map':() => { autoMapFields(); renderMapping(); toast('已按表头名称重新匹配，请核对列地图。'); },
      inherit:inheritPrevious,
      'toggle-flag':toggleRowFlag,
      'cancel-flag':() => $('#flag-dialog').close(),

      'toggle-fill':() => { document.body.classList.toggle('fill-mode'); syncFillButton(); },
      guide:openGuide,
      'close-guide':() => closeGuide('forever'),
      'reset-layout':() => {
        try { localStorage.removeItem(PREF_KEY); } catch (error) { /* 忽略 */ }
        location.reload();
      },
      'guide-today':() => closeGuide('today'),
      'frame-strip':() => toggleFrameStrip(),
      'batch-complete':batchComplete,
      'batch-clear':() => { state.selected.clear(); renderList(); },
      'resume-last':() => {
        const data = readResume();
        if (!data) { toast('还没有可以恢复的位置。'); return; }
        if (openRow(Number(data.row),{saved:true, at:Number(data.time) || 0})) {
          toast(`已回到上次：第 ${data.row} 条`);
        }
      },
      resume:() => {
        const rows = state.view === 'list' ? state.filteredRows : taskRows();
        const row = pendingQueue.first(rows);
        if (row !== undefined) openRow(row,{saved:true,focus:true});
      },
      terms:openTermMenu,
      'close-terms':() => $('#term-menu')?.hidePopover(),
      'toggle-inspector':() => {
        const on = $('#wb')?.classList.toggle('inspector-collapsed');
        $('#insp-button')?.setAttribute('aria-pressed', String(!on));
      },
      'toggle-timeline':() => {
        const on = $('#wb')?.classList.toggle('timeline-collapsed');
        $('#timeline-button')?.setAttribute('aria-pressed', String(!on));
        renderTimeline();
      }, 'confirm-mapping':() => confirmMapping(), 'confirm-start':() => confirmMapping(true),
      list:showList,
      work:() => { if (!state.workbook) return; if (state.row && taskRows().includes(state.row)) showView('work'); else openRow(taskRows().find(item => !state.completed[rowKey(item)]) ?? taskRows()[0], {saved:true}); },
      preview:() => { if (!state.workbook) return; if (qc) qc.showReport(); else { showView('preview'); renderPreview(); } }, download:exportWorkbook,
      'unlock-question':() => { state.unlockedQuestion[state.row] = true; renderEditor(); requestAnimationFrame(() => fieldControl('question')?.focus()); },
      'bind-video-folder':() => $('#video-folder')?.click(),
      rules:() => showDrawer('rules'), index:() => showDrawer('index'), source:() => showDrawer('source'), 'close-drawer':() => { $('#drawer').hidden = true; },
      'delete-track-menu':openTrackDeletion, 'confirm-delete-track':deleteTrack,
      'cancel-delete-track':() => $('#delete-track-menu').hidePopover(), 'cancel-add-track':() => $('#add-track-menu').hidePopover(),
      'add-track':openTrackAddition, tags:openTagControls, 'close-tags':() => ($('#tag-system-menu').hidden = true),
      'new-custom-tag':() => tagSystem.openAdd([]), 'close-custom-tag':() => $('#custom-tag-dialog')?.close(),
      'new-sheet-term':() => openSheetTermEditor(0), 'close-term-dialog':() => $('#term-dialog')?.close(),
      'insert-term':() => { const text = $('#annotation-term')?.value; if (text) insertIndex(text); },
      'previous-record':() => switchAnnotation(-1), 'next-record':() => switchAnnotation(1),
      save:saveDraft, complete:completeVideo, 'save-record':completeRow, 'save-next':saveAndAdvance,
      'new-record':() => { $('#new-annotation-error').textContent=''; $('#new-annotation-dialog').showModal(); },
      'cancel-new':() => $('#new-annotation-dialog').close(), 'confirm-new':createAnnotation, 'copy-record':copyAnnotation, 'delete-record':deleteAnnotation,
      validate:() => { showRowIssues(validateRow(),false); showDrawer('validation'); },
      'retry-media':() => setMedia(true), 'bind-media':() => $('#local-video').click(),
      play:togglePlay, back:() => stepPlayback(-1000), forward:() => stepPlayback(1000),
      loop:() => { state.loop = !state.loop; if (state.loop) seekTo(playbackRange().start); updateStatus(); },
      next:() => {
        const videos = navVideos();
        const index = videos.findIndex(row => videoKey(row) === videoKey());
        if (index >= 0 && videos[index+1] !== undefined) openVideo(videos[index+1]);
      },
      'prev-video':() => {
        const videos = navVideos();
        const index = videos.findIndex(row => videoKey(row) === videoKey());
        if (index > 0) openVideo(videos[index-1]);
      },
      'zoom-in':() => setZoom(state.zoom*1.4),
      'zoom-out':() => setZoom(state.zoom/1.4),
      'range-now':() => setRangeEndpoint('start'),
      'range-end':() => setRangeEndpoint('end'),
      'prev-frame':() => stepFrame(-1),
      'next-frame':() => stepFrame(1),
      'play-range':() => {
        const range = rowRange();
        if (range.start === null || range.end === null || range.end-range.start<100) { toast('请先设置有效的起止时间。'); return; }
        state.loop = true;
        seekTo(range.start);
        updateStatus();
        if ($('#video').paused) togglePlay();
      }
    };
    actions[action]?.();
  }

  function openVideo(row) {
    const rows = videoRows(row).sort((a,b)=>a-b);
    return openRow(rows.find(item => !state.completed[rowKey(item)]) ?? rows[0]);
  }

  function setZoom(value) {
    state.zoom = Math.max(1,Math.min(8,Math.round(value*100)/100));
    const label = $('#zoom-label');
    if (label) label.textContent = `${Math.round(state.zoom*100)}%`;
    renderTimeline();
  }

  function chooseRole(role, value) {
    if (!fieldAddress(role) || cellReadOnly(fieldAddress(role))) return;
    setField(role, value);
    if (role === 'answerability') renderEditor();
    else [...document.querySelectorAll(`[data-field="${role}"]`)].forEach(node => { if (node.value === value) node.checked = true; });
    if (state.errors.length) showRowIssues(validateRow(), false);
  }

  function saveLayout() {
    try { localStorage.setItem(PREF_KEY,JSON.stringify({trackLayouts:state.trackLayouts,timelineHeight:state.timelineHeight})); }
    catch (error) { toast(`布局保存失败：${error.message}`); }
  }

  function snapTime(ms, laneWidth) {
    const tolerance = Math.max(25, (10 / Math.max(1, laneWidth)) * state.duration);
    const candidates = [0, state.duration];
    const current = Math.round(($('#video')?.currentTime || 0) * 1000);
    if (current > 0) candidates.push(current);
    for (const row of videoRows()) {
      if (row === state.row) continue;
      const range = rowRange(row);
      if (range.start !== null) candidates.push(range.start);
      if (range.end !== null) candidates.push(range.end);
    }
    let best = null;
    for (const candidate of candidates) {
      if (Math.abs(candidate - ms) > tolerance) continue;
      if (best === null || Math.abs(candidate - ms) < Math.abs(best - ms)) best = candidate;
    }
    return best === null ? ms : best;
  }

  function startDrag(event) {
    const edge = event.target.closest('[data-edge]');
    if (!edge || !event.isPrimary || !state.duration) return;
    const row = Number(edge.dataset.dragRow);
    const role = edge.dataset.edge;
    const address = fieldAddress(role,row);
    if (!address || cellReadOnly(address)) { toast('该时间字段只读，不能拖动。'); return; }
    event.preventDefault();
    const lane = edge.closest('.track-lane').getBoundingClientRect();
    if (row !== state.row && !openRow(row)) return;
    const clip = $(`#timeline .clip[data-row="${row}"]`);
    state.loop = false;
    $('#video').pause();
    const move = pointer => {
      if (pointer.pointerId !== event.pointerId) return;
      const range = rowRange();
      const raw = Math.round(Math.max(0,Math.min(1,(pointer.clientX-lane.left)/lane.width))*state.duration);
      const ms = snapTime(raw, lane.width);
      const bounded = role === 'start' ? Math.max(0,Math.min(range.end-100,ms)) : Math.min(state.duration,Math.max(range.start+100,ms));
      const value = (bounded/1000).toFixed(3);
      setField(role,value);
      const input = fieldControl(role);
      if (input) input.value = value;
      const {start,end} = rowRange();
      if (clip) {
        clip.style.left = `${start/state.duration*100}%`;
        clip.style.width = `${(end-start)/state.duration*100}%`;
      }
      seekTo(bounded);
      updateStatus();
    };
    const finish = pointer => {
      if (pointer.pointerId !== event.pointerId) return;
      document.removeEventListener('pointermove',move);
      document.removeEventListener('pointerup',finish);
      document.removeEventListener('pointercancel',finish);
      renderTimeline();
      if (state.errors.length) showRowIssues(validateRow(),false);
    };
    document.addEventListener('pointermove',move);
    document.addEventListener('pointerup',finish);
    document.addEventListener('pointercancel',finish);
  }

  function setTimelineHeight(height) {
    state.timelineHeight = Math.max(90,Math.min(420,Number(height) || 180));
    document.documentElement.style.setProperty('--timeline-height',`${state.timelineHeight}px`);
    $('#timeline-resize').setAttribute('aria-valuenow',String(state.timelineHeight));
  }

  function setupVideoResize() {
    const handle = $('#video-resize');
    const stage = document.querySelector('.wb-stage > .video-stage');
    if (!handle || !stage) return;
    const apply = height => {
      const max = Math.max(200, stage.parentElement.clientHeight - 220);
      const clamped = Math.max(160, Math.min(max, Math.round(height)));
      stage.style.flex = '0 0 ' + clamped + 'px';
      return clamped;
    };
    try {
      const prefs = JSON.parse(localStorage.getItem(PREF_KEY) || 'null');
      if (prefs && 'videoHeight' in prefs) { delete prefs.videoHeight; localStorage.setItem(PREF_KEY, JSON.stringify(prefs)); }
    } catch (error) { /* 忽略 */ }
    const remember = () => { /* 高度只在本会话生效，避免旧值把画面钉死 */ };
    handle.addEventListener('pointerdown', event => {
      event.preventDefault();
      const startY = event.clientY;
      const startHeight = stage.getBoundingClientRect().height;
      handle.setPointerCapture(event.pointerId);
      const move = pointer => apply(startHeight + (pointer.clientY - startY));
      const end = () => { handle.removeEventListener('pointermove', move); remember(); };
      handle.addEventListener('pointermove', move);
      handle.addEventListener('lostpointercapture', end, {once:true});
    });
    handle.addEventListener('dblclick', () => {
      stage.style.flex = '1 1 auto';
      try {
        const prefs = JSON.parse(localStorage.getItem(PREF_KEY) || '{}');
        delete prefs.videoHeight;
        localStorage.setItem(PREF_KEY, JSON.stringify(prefs));
      } catch (error) { /* 忽略 */ }
      toast('视频高度已恢复为自适应。');
    });
    handle.addEventListener('keydown', event => {
      if (!['ArrowUp','ArrowDown'].includes(event.key)) return;
      event.preventDefault();
      apply(stage.getBoundingClientRect().height + (event.key === 'ArrowUp' ? -24 : 24));
      remember();
    });
  }

  const GUIDE_KEY = 'framewords-guide-seen';
  const GUIDE_DAY_KEY = 'framewords-guide-day';

  function todayKey() {
    const now = new Date();
    return now.getFullYear() + '-' + String(now.getMonth()+1).padStart(2,'0') + '-' + String(now.getDate()).padStart(2,'0');
  }

  function openGuide() {
    const dialog = $('#guide-dialog');
    if (dialog && !dialog.open) dialog.showModal();
  }

  function closeGuide(mode) {
    $('#guide-dialog')?.close();
    try {
      if (mode === 'today') localStorage.setItem(GUIDE_DAY_KEY, todayKey());
      else localStorage.setItem(GUIDE_KEY, '1');
    } catch (error) { /* 忽略 */ }
  }

  function maybeShowGuide() {
    try {
      if (localStorage.getItem(GUIDE_KEY) === '1') return;
      if (localStorage.getItem(GUIDE_DAY_KEY) === todayKey()) return;
    } catch (error) { return; }
    if (state.guideShown) return;
    state.guideShown = true;
    setTimeout(openGuide, 700);
  }

  function setupSplit() {
    const split = $('#wb-split');
    const body = $('#wb-body');
    if (!split || !body) return;
    const apply = width => {
      const clamped = Math.max(300, Math.min(560, Math.round(width)));
      body.style.setProperty('--inspector-width', clamped + 'px');
    };
    try {
      const saved = Number(JSON.parse(localStorage.getItem(PREF_KEY) || 'null')?.inspectorWidth);
      if (saved) apply(saved);
    } catch (error) { /* 忽略损坏的偏好 */ }
    split.addEventListener('pointerdown', event => {
      event.preventDefault();
      const startX = event.clientX;
      const startWidth = $('#inspector')?.offsetWidth || 360;
      split.setPointerCapture(event.pointerId);
      const move = pointer => apply(startWidth + (document.body.dataset.inspector === 'left' ? 1 : -1) * (pointer.clientX - startX));
      const end = () => {
        split.removeEventListener('pointermove', move);
        try {
          const prefs = JSON.parse(localStorage.getItem(PREF_KEY) || '{}');
          prefs.inspectorWidth = $('#inspector')?.offsetWidth || 360;
          localStorage.setItem(PREF_KEY, JSON.stringify(prefs));
        } catch (error) { /* 忽略 */ }
      };
      split.addEventListener('pointermove', move);
      split.addEventListener('lostpointercapture', end, {once:true});
    });
    split.addEventListener('keydown', event => {
      if (!['ArrowLeft','ArrowRight'].includes(event.key)) return;
      event.preventDefault();
      apply((($('#inspector')?.offsetWidth || 360) + (event.key === 'ArrowLeft' ? 20 : -20)));
    });
  }

  function setupTimelineResize() {
    const separator = $('#timeline-resize');
    if (!separator) return;
    separator.addEventListener('pointerdown',event => {
      event.preventDefault();
      const startY = event.clientY;
      const height = $('#timeline').offsetHeight;
      const move = pointer => setTimelineHeight(height+startY-pointer.clientY);
      separator.setPointerCapture(event.pointerId);
      const end = () => { separator.removeEventListener('pointermove',move); saveLayout(); };
      separator.addEventListener('pointermove',move);
      separator.addEventListener('lostpointercapture',end,{once:true});
    });
    separator.addEventListener('keydown',event => {
      if (!['ArrowUp','ArrowDown'].includes(event.key)) return;
      event.preventDefault();
      setTimelineHeight(state.timelineHeight+(event.key === 'ArrowUp' ? 20 : -20));
      saveLayout();
    });
    setTimelineHeight(state.timelineHeight);
  }


  function setupEvents() {
    $('#flag-dialog form').addEventListener('submit', event => {
      event.preventDefault();
      const reason = new FormData(event.currentTarget).get('reason').trim();
      $('#flag-dialog').close();
      toggleRowFlag(reason);
    });
    $('#toast').addEventListener('mouseenter',()=>clearTimeout(state.toastTimer));
    $('#toast').addEventListener('mouseleave',()=>{
      clearTimeout(state.toastTimer);
      state.toastTimer = setTimeout(()=>{ $('#toast').hidden = true; },Number($('#toast').dataset.duration) || 5000);
    });
    $('#add-track-form').addEventListener('submit',event=>{event.preventDefault(); addTrack();});
    $('#term-edit-form')?.addEventListener('submit',event=>{event.preventDefault(); saveSheetTermEditor();});
    $('#term-form')?.addEventListener('submit',event=>{
      event.preventDefault();
      const input = $('#term-input');
      addTerm(input?.value);
      if (input) input.value = '';
    });
    document.addEventListener('click',event => {
      seekTimeline(event);
      const target = event.target.closest('button,[data-row]');
      if (!target) return;
      if (target.dataset.ioExport) { exportVideoFormat(target.dataset.ioExport); return; }
      if (target.dataset.previewSheet !== undefined) {
        state.mappingPreview = target.dataset.previewSheet;
        renderMapping();
        return;
      }
      if (target.dataset.previewSource) {
        const name = state.config[target.dataset.previewSource];
        if (name) { state.mappingPreview = name; renderMapping(); }
        return;
      }
      if (target.dataset.sheetTermEdit) { openSheetTermEditor(Number(target.dataset.sheetTermEdit)); return; }
      if (target.dataset.action) {
        if (target.closest('#record-menu')) $('#record-menu').hidePopover();
        routeAction(target.dataset.action);
      }
      if (target.dataset.row && !event.target.closest('[data-edge]') && !event.target.closest('.pick')) openRow(target.dataset.row,{review:target.hasAttribute('data-review-issue')});
      if (target.dataset.videoOpen) openVideo(Number(target.dataset.videoOpen));
      if (target.dataset.term) useTerm(target.dataset.term);
      if (target.dataset.frameSeek) { state.loop = false; seekTo(Number(target.dataset.frameSeek)); return; }
      if (target.dataset.duration) setDuration(Number(target.dataset.duration));
      if (target.dataset.termUse) useTerm(target.dataset.termUse);
      if (target.dataset.termDel) removeTerm(target.dataset.termDel);
      if (target.dataset.mapMode) {
        state.mappingMode = target.dataset.mapMode;
        renderMapping(`[data-map-mode="${state.mappingMode}"]`);
      }
      if (target.dataset.filter || target.dataset.queueMode) {
        if (target.dataset.filter) state.filter = target.dataset.filter;
        if (target.dataset.queueMode) state.queueMode = target.dataset.queueMode;
        state.storyboardPage = 0;
        renderList();
        $(target.dataset.filter ? '[data-filter][aria-pressed="true"]' : '[data-queue-mode][aria-pressed="true"]').focus({preventScroll:true});
      }
      if (target.dataset.storyPage !== undefined) {
        state.storyboardPage = Number(target.dataset.storyPage);
        renderList();
        $('.storyboard-card')?.focus();
      }
      if (target.dataset.insert !== undefined) insertIndex(target.dataset.insert);
      if (target.dataset.errorRole) {
        $('#drawer').hidden = true;
        focusEditorField(target.dataset.errorRole);
      }
    });
    document.addEventListener('focusin',event => {
      if (event.target.matches('#editor-content textarea[data-field]')) {
        state.focusedField = event.target.dataset.field;
        window.FramewordsIO.placeTermRail(event.target);
      }
    });
    document.addEventListener('input',event => {
      if (event.target.id === 'task-search') {
        if (event.isComposing) return;
        const {value, selectionStart, selectionEnd} = event.target;
        state.listQuery = value;
        state.storyboardPage = state.listIndex = 0;
        renderList();
        const search = $('#task-search');
        search.focus({preventScroll:true});
        search.setSelectionRange(selectionStart,selectionEnd);
        return;
      }
      const target = event.target;
      const role = target.dataset.field;
      if (role && setField(role,target.value)) {
        if (state.errors.length) showRowIssues(validateRow(),false);
        if (['start','end'].includes(role)) { renderTimeline(); updateStatus(); }
      }
      if (target.id === 'tag-search') {
        const query = target.value.trim();
        document.querySelectorAll('#tag-system-content .tag-node-row').forEach(label => {
          label.hidden = !!query && !label.textContent.includes(query);
        });
        document.querySelectorAll('#tag-system-content .tag-node').forEach(node => {
          if (!query) { node.hidden = false; return; }
          node.hidden = ![...node.querySelectorAll('.tag-node-row')].some(label => !label.hidden);
        });
      }
      if (target.id === 'index-search') { const start = target.selectionStart; showDrawer('index',target.value); $('#index-search').focus(); $('#index-search').setSelectionRange(start,start); }
    });
    document.addEventListener('change',handleChange);
    document.addEventListener('pointerdown',startDrag);
    document.addEventListener('dblclick', event => {
      if (state.view !== 'work' || !state.duration) return;
      const lane = event.target.closest('#timeline .track .track-lane');
      if (!lane || event.target.closest('.clip')) return;
      const bounds = lane.getBoundingClientRect();
      const ms = Math.round(Math.max(0,Math.min(1,(event.clientX-bounds.left)/bounds.width))*state.duration);
      seekTo(ms);
      routeAction('new-record');
    });
    $('#video-folder')?.addEventListener('change', event => { if (event.target.files?.length) bindVideoFiles(event.target.files); event.target.value = ''; });
    $('#excel-file').addEventListener('change',async event => { const file = event.target.files[0]; if (file) await importTaskFile(file); event.target.value = ''; });
    $('#media-import-files').addEventListener('change', event => {
      importDroppedFiles(Array.from(event.target.files));
      event.target.value = '';
    });
    document.addEventListener('dragover', event => { if (state.view === 'import') { event.preventDefault(); $('#drop-zone')?.classList.add('drag-over'); } });
    document.addEventListener('dragleave', event => { if (state.view === 'import' && !event.relatedTarget) $('#drop-zone')?.classList.remove('drag-over'); });
    document.addEventListener('drop', async event => {
      if (state.view !== 'import') return;
      event.preventDefault();
      $('#drop-zone')?.classList.remove('drag-over');
      await importDroppedFiles(Array.from(event.dataTransfer?.files || []));
    });
    $('#video').addEventListener('loadedmetadata',handleMediaReady);
    $('#video').addEventListener('pause',saveResume);
    $('#video').addEventListener('loadeddata',handleMediaReady);
    $('#video').addEventListener('error',handleMediaError);
    for (const event of ['timeupdate','seeking','seeked','play','pause']) $('#video').addEventListener(event,updatePlayback);
    $('#video').addEventListener('seeked', () => {
      clearTimeout(state.seekTimer);
      if (state.seekWarning) { state.seekWarning = false; $('#media-warning').hidden = true; }
    });
    trackPlaybackFrames();
    $('#video').addEventListener('ended',() => { if (state.loop) { seekTo(playbackRange().start); togglePlay(); } });
    $('#scrubber').addEventListener('input',event => { state.loop = false; seekTo(Number(event.target.value)); updateStatus(); });
    document.addEventListener('keydown',event => {
      if (state.view === 'list' && !event.isComposing && !event.ctrlKey && !event.metaKey && !event.altKey) {
        const origin = event.target instanceof Element ? event.target : document.body;
        if (origin.closest('input, select, textarea')) return;
        const rows = [...document.querySelectorAll('#list-view .task-row')];
        if (!rows.length) return;
        const listKey = event.key.toLowerCase();
        if (listKey === 'arrowdown' || listKey === 'j') { event.preventDefault(); state.listIndex = Math.min(rows.length-1, state.listIndex+1); paintListFocus(); return; }
        if (listKey === 'arrowup' || listKey === 'k') { event.preventDefault(); state.listIndex = Math.max(0, state.listIndex-1); paintListFocus(); return; }
        if (event.key === 'Enter') { event.preventDefault(); const row = rows[state.listIndex]; if (row) openRow(Number(row.dataset.row)); return; }
      }
      if (state.view === 'mapping' && event.key === 'Enter' && !event.isComposing && !event.target.closest('select, input[type="number"], button')) {
        event.preventDefault();
        confirmMapping(true);
        return;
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
      // 输入态全局媒体热键：光标在文本框打字时也能直接控视频、打时间点，双手不离键盘
      if ((event.ctrlKey || event.metaKey) && event.code === 'Space' && !event.repeat) {
        event.preventDefault();
        togglePlay();
        return;
      }
      if (event.altKey && !event.ctrlKey && !event.metaKey) {
        if (key === 'f' && !event.repeat) { event.preventDefault(); toggleRowFlag(); return; }
        if (key === 'j' || key === 'l') { event.preventDefault(); stepPlayback((key === 'j' ? -1 : 1) * (event.shiftKey ? 200 : 1000)); return; }
        if ((key === 'i' || key === 'o') && !event.repeat) { event.preventDefault(); setRangeEndpoint(key === 'i' ? 'start' : 'end'); return; }
        if (key === 'p' && !event.repeat) { event.preventDefault(); routeAction('play-range'); return; }
        if (/^[1-3]$/.test(key) && !event.target.closest('input,textarea')) { event.preventDefault(); chooseRole('source', ['视觉','声音','视听共同'][Number(key)-1]); return; }
      }
      if (event.target.matches('.clip') && ['Enter',' '].includes(event.key)) {
        event.preventDefault();
        openRow(event.target.dataset.row);
        return;
      }
      if (event.altKey || event.ctrlKey || event.metaKey || event.target.closest('input,textarea,select,[contenteditable],#drawer')) return;
      if (['arrowleft','arrowright'].includes(key) && (event.shiftKey || event.target.matches('[data-timeline-seek]'))) {
        event.preventDefault();
        stepPlayback((key === 'arrowleft' ? -1 : 1)*(event.shiftKey ? 100 : 1000));
      }
      if (/^[1-4]$/.test(key) && typeOf(state.row) === TYPE_NAMES[1]) { event.preventDefault(); chooseRole('answerability', ANSWERABILITY[Number(key)-1]); return; }
      if (key === 'r' && !event.repeat) { event.preventDefault(); if (!$('#drawer').hidden && state.drawer === 'rules') $('#drawer').hidden = true; else showDrawer('rules'); return; }
      if (key === 'n' && !event.repeat) { event.preventDefault(); routeAction('new-record'); return; }
      if (key === 'escape' && $('#guide-dialog')?.open) { closeGuide('forever'); return; }
      if (event.key === '?' && !event.repeat) { event.preventDefault(); $('#shortcut-guide')?.togglePopover(); return; }
      if (key === '[' ) { event.preventDefault(); switchAnnotation(-1); return; }
      if (key === ']' ) { event.preventDefault(); switchAnnotation(1); return; }
      if (key === ',' || key === '.') {
        event.preventDefault();
        const direction = key === ',' ? -1 : 1;
        if (event.shiftKey) stepPlayback(direction * 400); else stepFrame(direction);
        return;
      }
      if (key === '=' || key === '+') { event.preventDefault(); setZoom(state.zoom*1.25); return; }
      if (key === '-') { event.preventDefault(); setZoom(state.zoom/1.25); return; }
      if (key === 'j' || key === 'l') { event.preventDefault(); stepPlayback(key === 'j' ? -1000 : 1000); }
      if ((key === 'i' || key === 'o') && !event.repeat) { event.preventDefault(); setRangeEndpoint(key === 'i' ? 'start' : 'end'); }
      if ((key === 'k' || event.code === 'Space' && !event.target.closest('button,summary,a')) && !event.repeat) { event.preventDefault(); togglePlay(); }
    });
    window.addEventListener('pagehide',() => { if (state.saveTimer) saveDraft(); });
    window.addEventListener('hashchange',() => { if (location.hash === '#import') { showView('import'); renderImport(); } });
    setupTimelineResize();
    setupSplit();
    setupVideoResize();
    requestAnimationFrame(() => {
      const stage = document.querySelector('.wb-stage > .video-stage');
      const body = $('#wb-body');
      if (!stage || !body) return;
      if (stage.getBoundingClientRect().height < 220) {
        stage.style.flex = '1 1 auto';
        body.style.gridTemplateRows = 'minmax(0,1fr)';
        body.style.alignItems = 'stretch';
        console.warn('[剪迹] 检测到画面高度异常，已强制恢复自适应布局');
      }
    });
  }

  function handleChange(event) {
    const target = event.target;
    if (target.dataset.pick) {
      const row = Number(target.dataset.pick);
      if (target.checked) state.selected.add(row); else state.selected.delete(row);
      renderList();
      return;
    }
    if (target.id === 'annotation-select') {
      if (!openRow(Number(target.value))) target.value = String(state.row);
      return;
    }
    if (target.id === 'video-switch') {
      if (!openVideo(Number(target.value))) renderWorkHeader();
      return;
    }
    if (target.id === 'record-track') { const layout = trackLayout(); if (target.value === '') delete layout.assignments[state.row]; else layout.assignments[state.row] = Number(target.value); saveLayout(); renderTimeline(); return; }
    if (target.id === 'new-annotation-type') $('#description-scope-field').hidden = target.value !== TYPE_NAMES[0];
    if (target.dataset.mapColumn) {
      const column = target.dataset.mapColumn;
      for (const [role,mapped] of Object.entries(state.config.fields)) if (mapped === column || (target.value && role === target.value)) delete state.config.fields[role];
      if (target.value) state.config.fields[target.value] = column;
      renderMapping(`[data-map-column="${column}"]`);
      return;
    }
    if (target.dataset.map || target.dataset.sheetRole || ['sheet-select','header-row','default-type'].includes(target.id)) {
      if (target.dataset.map) state.config.fields[target.dataset.map] = target.value;
      if (target.dataset.sheetRole) state.config[target.dataset.sheetRole] = target.value;
      if (target.id === 'sheet-select') { state.config.sheet = target.value; state.mappingPreview = ''; state.config.header = 1; state.row = null; autoMapFields(); }
      if (target.id === 'header-row') { state.config.header = Math.max(1,Math.trunc(Number(target.value)) || 1); autoMapFields(); }
      if (target.id === 'default-type') state.config.defaultType = target.value;
      renderMapping(`#${target.id}`);
      return;
    }
    if (target.id === 'auto-skip-preflight') {
      try { localStorage.setItem('jianji-auto-skip-preflight', target.checked ? '1' : '0'); } catch {}
      return;
    }
    if (target.dataset.field) {
      const role = target.dataset.field;
      setField(role,target.value);
      if (role === 'answerability') {
        renderEditor();
        return;
      }
      if (role === 'scope') {
        if (target.value === '整段') { setField('start',''); setField('end',''); }
        renderEditor();
        fieldControl('scope')?.focus({preventScroll:true});
      }
      if (['start','end'].includes(role)) {
        const time = rowRange()[role];
        state.loop = false;
        syncTimeFormatHints();
        if (time !== null && time >= 0 && time <= state.duration) seekTo(time);
      }
      if (state.errors.length) showRowIssues(validateRow(),false);
      if (['start','end','scope'].includes(role)) { renderTimeline(); updateStatus(); }
    }
    if (target.id === 'annotation-term') $('[data-action="insert-term"]').disabled = !target.value;
    if (target.id === 'speed') $('#video').playbackRate = Number(target.value);
    if (target.id === 'embedded-media' && target.value) { state.bindings[videoKey()] = embeddedUrl(target.value); setMedia(); }
    if (target.id === 'local-video' && target.files[0]) {
      const key = videoKey();
      const urlKey = `local-${key}`;
      const previous = state.urls.get(urlKey);
      const url = URL.createObjectURL(target.files[0]);
      state.urls.set(urlKey,url);
      state.bindings[key] = url;
      setMedia();
      if (previous) URL.revokeObjectURL(previous);
      target.value = '';
      toast('已绑定本地视频用于播放，原视频列未修改。');
    }
  }

  const LAYOUT_VERSION = 'v3';
  try {
    const stored = JSON.parse(localStorage.getItem(PREF_KEY) || 'null');
    if (stored && stored.layoutVersion !== LAYOUT_VERSION) {
      localStorage.setItem(PREF_KEY, JSON.stringify({ layoutVersion: LAYOUT_VERSION }));
    } else if (!stored) {
      localStorage.setItem(PREF_KEY, JSON.stringify({ layoutVersion: LAYOUT_VERSION }));
    }
  } catch (error) { /* 忽略 */ }
  try { const preferences = JSON.parse(localStorage.getItem(PREF_KEY) || 'null'); if (preferences) { state.trackLayouts = preferences.trackLayouts || {}; state.timelineHeight = preferences.timelineHeight || 228; } }
  catch (error) { queueMicrotask(() => toast(`布局读取失败：${error.message}`)); }
  const isPublishedResultsRoute = () => !QC_MODE &&
    new URLSearchParams(location.search).get('sample') === 'completed';

  function loadPublishedResults() {
    const sample = window.JianjiCompletedCases.video;
    return loadWorkbook(Uint8Array.from(atob(sample.data), char => char.charCodeAt(0)), sample.fileName, true, {
      silent:true, restoreWork:true, publishedResults:true
    });
  }

  async function openReviewRoute() {
    const route = location.hash.slice(1);
    if (isPublishedResultsRoute() && route === 'tasks') { await loadPublishedResults(); return; }
    const routes = { mapping:'mapping', tasks:'list', description:2, qa:3, event:4, rules:2, index:2, preview:'preview' };
    if (!Object.hasOwn(routes,route)) return;
    await loadWorkbook(Uint8Array.from(atob(SAMPLE_BASE64),(char) => char.charCodeAt(0)),'视频标注示例.xlsx',true);
    if (!state.workbook) return;
    if (typeof routes[route] === 'number') { openRow(routes[route]); if (['rules','index'].includes(route)) showDrawer(route); }
    else { showView(routes[route]); if (route === 'tasks') renderList(); if (route === 'preview') renderPreview(); }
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
    kind:'video', groupNoun:'视频', typeNames:TYPE_NAMES, toast,
    hash:() => state.workbook.hash, sheetName:() => state.config.sheet, fileName:() => state.workbook.fileName,
    taskRows, typeOf, validate:(row) => validateRow(row),
    isAnnotated:(row) => !!state.completed[rowKey(row)] || valueOf('status',row) === '已标注',
    groupLabel:(row) => `${valueOf('id',row) || '视频'} · ${videoReference(row).split(/[\\/]/).pop() || '待绑定'}`,
    // 实时质检时只把质检员改过的单元格算作质检修改；判定后任何一方再改动都会要求重新确认。
    rowSignature:(row) => JSON.stringify([qcRowPatches(row).map(patch=>[patch.address,patch.value]),addedRecord(row) ? Object.entries(addedRecord(row).cells).filter(([column])=>!QC_ROLES.some(role=>state.config.fields[role] === column)) : null]),
    addQcColumns, writeQcCells, qcColumns,
    rowChanges:(row) => qcRowPatches(row).filter(patch=>!live || live.editedByQc(patchKey(dataSheet(),patch.address))).map(patch=>({role:patch.role,label:LABELS[patch.role] || patch.address,address:patch.address,original:patch.original,value:patch.value})),
    revertRow:(row) => { for (const patch of qcRowPatches(row)) delete state.patches[patchKey(dataSheet(),patch.address)]; saveDraft(); },
    statusPatch:(row,value) => { const address = fieldAddress('status',row); return address && !cellReadOnly(address) ? {path:dataSheet().path,address,value,type:'inlineStr'} : null; },
    openRow:(row) => openRow(row,{saved:true}), currentRow:() => state.row, showView, saveDraft, buildExportParts,
    loadWorkbook:(bytes,fileName,base) => loadWorkbook(bytes,fileName,base), confirmMapping, hasWorkbook:() => !!state.workbook,
    refreshHeader:renderWorkHeader,
    rerender:() => { renderWorkHeader(); renderEditor(); renderTimeline(); updateStatus(); }
  }) || null;

  setupEvents();
  if (QC_MODE || location.hash === '#import') { showView('import'); renderImport(); }
  openReviewRoute();
  if (new URLSearchParams(location.search).get('handoff') === '1') {
    window.FramewordsHandoff?.consumePendingWorkbook().then((item) => {
      if (item?.bytes) {
        history.replaceState(null, '', location.pathname);
        loadWorkbook(new Uint8Array(item.bytes), item.fileName, false, { media:item.media, startMedia:!!item.media?.length });
      } else { showView('import'); renderImport(); toast('首页文件交接失败，请在这里重新选择文件。'); }
    });
  } else if (!QC_MODE && !location.hash) {
    (async () => {
      const resume = new URLSearchParams(location.search).get('resume');
      const saved = await window.FramewordsIO?.loadActiveWorkbook('video', resume);
      if (state.workbook) return;
      if (resume && !saved?.bytes) {
        showView('import'); renderImport();
        toast('原工作簿不在本机缓存中，请选择原文件恢复草稿。');
        return;
      }
      if (saved?.bytes) {
        await loadWorkbook(new Uint8Array(saved.bytes), saved.fileName, false, { silent:true, restoreWork:true, expectedHash:resume, media:saved.media, fromCache:true });
      } else {
        await loadPublishedResults();
      }
    })();
  }

  // ---------------------------------------------------------------- 实时同步接入（标注端共享进度；质检端 ?mode=qc&live=会话 实时质检）
  live = window.FramewordsLive?.attach({
    kind:'video', isQc:QC_MODE, state, groupDoneKey:'videoCompleted', groupNoun:'视频', toast, labels:LABELS, qcRoles:QC_ROLES, qcCells,
    view:() => state.view, hasWorkbook:() => !!state.workbook, currentRow:() => state.row, taskRows,
    rowLabel:(row) => String(valueOf('id',row) || ''),
    progress:() => ({ done:taskRows().filter(row=>state.completed[rowKey(row)]).length, total:taskRows().length }),
    openRow:(row) => openRow(row,{saved:true}), showList, saveDraft, confirmMapping, loadWorkbook:(bytes,fileName,base) => loadWorkbook(bytes,fileName,base),
    refreshHeader:() => { if (state.view === 'work' && state.row) renderWorkHeader(); },
    refresh:() => {
      if (state.view === 'work' && state.row) { renderWorkHeader(); renderEditor(); renderTimeline(); updateStatus(); }
      else if (state.view === 'list') showList();
      else if (state.view === 'mapping') renderMapping();
    }
  }) || null;
})();


