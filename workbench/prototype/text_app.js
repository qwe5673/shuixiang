(() => {
  'use strict';
  // 剪迹 · 文本标注工作台（单轮对话 / 多轮对话）
  // 数据模型：一行是一个对话。每一轮由一组列组成（提问、回答、审核结果、错误类型、问题备注、改写回答等），
  // 单轮对话是只有 1 轮的特例；多轮对话在同一行里横向排开第 2、3…轮的同一组列。
  // 一个工作簿可以有多张数据表（例如“单轮问答”“多轮问答”），每张表各自记住映射，切换后分别标注，一起导出。
  const QC_MODE = !!window.FramewordsQC?.isQcMode();
  const liveSession = new URLSearchParams(location.search).get('live');
  const DRAFT_KEY = QC_MODE && liveSession ? 'jianji-live-draft-' + liveSession : QC_MODE ? 'framewords-text-draft-qc-v1' : 'framewords-text-draft-v1';
  let qc = null, live = null;
  const PREF_KEY = 'framewords-text-layout-v1';
  const RESUME_KEY = 'framewords-text-resume-v1';
  const TERM_KEY = 'framewords-text-terms-v1';
  const TERM_USE_KEY = 'framewords-text-term-use-v1';
  const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const LABELS = { id:'编号', prompt:'用户提问', response:'模型回答', reference:'参考回答', verdict:'审核结果', tags:'问题标签', note:'问题备注', discard:'舍弃原因', source:'优质源', rewrite:'改写回答', remark:'备注', annotator:'标注人', status:'标注状态', qcResult:'质检结果', qcNote:'质检意见', qcBy:'质检员' };
  const TURN_ROLES = ['prompt','response','reference','verdict','tags','note','discard','source','rewrite'];
  const EDIT_ROLES = ['verdict','tags','note','discard','source','rewrite'];
  const TYPE_NAMES = ['单轮对话','多轮对话'];
  const DEFAULT_VERDICTS = ['通过','不通过-改写','舍弃'];
  // 按表头自动识别字段；顺序即优先级（“问题备注”先于“问题”，“交付response”先于“response”）。
  const HEADER_PATTERNS = [
    ['qcResult',/^质检(结果|判定|结论)/],['qcNote',/^质检(意见|备注|问题)/],['qcBy',/^质检(员|人)/],
    ['id',/^(编号|序号|id|任务编号|对话编号|题号)$/i],['remark',/^备注$/],['annotator',/标注人|标注员/],['status',/标注状态|^状态$/],
    ['discard',/舍弃/],['note',/原因|问题备注|问题说明|详细/],['reference',/参考|plus/i],['rewrite',/改写|交付/],['source',/优质源|来源链接|核验/],
    ['verdict',/审核结果|审核结论|是否通过/],['tags',/问题标签|错误类型|问题类型|标签/],
    ['prompt',/prompt|提问|问题|用户|query|指令/i],['response',/response|回答|回复|答案|模型输出/i]
  ];

  const $ = (selector) => document.querySelector(selector);
  const escapeHtml = (value) => String(value ?? '').replace(/[&<>"']/g, (char) => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[char]));
  const escapeXml = (value) => String(value ?? '').replace(/[&<>]/g, (char) => ({'&':'&amp;','<':'&lt;','>':'&gt;'}[char]));
  const nodes = (root, name) => Array.from(root.getElementsByTagNameNS('*', name));
  const textOf = (root, name) => nodes(root, name).map((node) => node.textContent).join('');
  const sourcePath = (base, target) => decodeURIComponent(new URL(target, `https://workbook.local/${base}`).pathname.slice(1));
  const relationsPath = (path) => path.replace(/([^/]+)$/, '_rels/$1.rels');
  const columnNumber = (column) => [...column].reduce((sum, char) => sum * 26 + char.charCodeAt(0) - 64, 0);
  const state = { workbook:null, config:null, patches:{}, completed:{}, turnSaved:{}, addedRows:[], deletedRows:[], groupCompleted:{}, row:null, turn:1, filter:'全部', typeFilter:'全部', errors:[], saveTimer:null, toastTimer:null, view:'import', focusedField:null, localWidth:375, collapsed:false, detailsHidden:false, termEdits:{}, mappingPreview:null, customTags:[], deletedTags:[], fontSize:14, showDiff:true, restoreImportedStatus:false, undo:[], redo:[], undoLock:false, listIndex:0 };

  // ---------------------------------------------------------------- 工作簿读取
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

  async function decodeWorkbook(bytes, fileName, base) {
    const parts = fflate.unzipSync(bytes);
    const workbookRel = [...readRelationships(parts,'_rels/.rels').values()].find((entry) => entry.type.endsWith('/officeDocument'));
    const path = workbookRel ? sourcePath('root.xml',workbookRel.target) : 'xl/workbook.xml';
    if (!parts[path]) throw new Error('不是可识别的 .xlsx 工作簿；旧版 .xls 请先另存为 .xlsx');
    const rels = readRelationships(parts,relationsPath(path));
    const stringsRel = [...rels.values()].find((entry) => entry.type.endsWith('/sharedStrings'));
    const stringsPath = stringsRel ? sourcePath(path, stringsRel.target) : null;
    const strings = stringsPath && parts[stringsPath] ? nodes(parseXml(fflate.strFromU8(parts[stringsPath])),'si').map((node) => nodes(node,'t').filter((item) => item.parentNode.localName !== 'rPh').map((item) => item.textContent).join('')) : [];
    const sheets = nodes(parseXml(fflate.strFromU8(parts[path])),'sheet').map((node) => ({ name:node.getAttribute('name'), ...parseSheet(parts,sourcePath(path,rels.get(node.getAttributeNS(REL_NS,'id')).target),strings) }));
    const hash = crypto.subtle ? [...new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))].map(value => value.toString(16).padStart(2,'0')).join('') : window.sha256(bytes);
    return { fileName, bytes, parts, sheets, hash, base:base || '' };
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
      window.FramewordsIO.saveDraft(DRAFT_KEY, { demo:state.workbook.isSample, hash:state.workbook.hash, fileName:state.workbook.fileName, config:state.config, patches:state.patches, completed:state.completed, turnSaved:state.turnSaved, termEdits:state.termEdits, customTags:state.customTags, deletedTags:state.deletedTags });
      $('#draft-status').textContent = `已存草稿 · 改 ${Object.keys(state.patches).length}`;
      $('#draft-status').dataset.state = 'saved'; updateRecordSaveStatus(); live?.changed(); return true;
    } catch (error) {
      $('#draft-status').textContent = '⚠ 本机草稿保存失败，请立即导出并保持页面打开';
      $('#draft-status').dataset.state = 'error'; updateRecordSaveStatus(); toast(`保存失败：${error.message}`); return false;
    }
  }
  function scheduleSave() {
    $('#draft-status').textContent = '● 修改已记录，等待保存本机草稿';
    $('#draft-status').dataset.state = 'pending';
    updateRecordSaveStatus();
    clearTimeout(state.saveTimer); state.saveTimer = setTimeout(saveDraft,500);
  }

  function showView(view) {
    state.view = view;
    const current = {mapping:'import'}[view] || view;
    document.querySelectorAll('.workflow-nav button').forEach(button => {
      if (button.dataset.action === current) button.setAttribute('aria-current','page');
      else button.removeAttribute('aria-current');
    });
    document.querySelectorAll('.popup:popover-open').forEach(panel => panel.hidePopover());
    $('#tag-system-menu').hidden = true;
    document.body.classList.toggle('work-mode',view === 'work');
    document.body.classList.toggle('mapping-mode',view === 'mapping' || (view === 'preview' && !qc));
    for (const name of ['import','mapping','list','work','preview']) $(`#${name}-view`).hidden = name !== view;
    $('#drawer').hidden = true;
  }

  function renderImport() {
    const draft = readSavedDraft();
    $('#import-view').innerHTML = `<div class="import-shell">
      ${draft ? `<div class="new-draft-note"><div><strong>存在本机草稿：${escapeHtml(draft.fileName)}</strong><p class="muted">重新选择同一原文件即可自动恢复全部审核进度</p></div><button class="accent-outline tiny" data-action="choose-file">选择原文件恢复</button></div>` : ''}
      <section class="import-stage" id="drop-zone">
        <div class="import-intro">
          <span class="import-eyebrow">DIALOGUE &amp; SFT ANNOTATION</span>
          <h1>文本对话标注工作台</h1>
          <p>拖入或选择单轮/多轮对话的 <code>.xlsx</code> 工作簿，逐轮判定审核结果、划词引用原文并完成回答改写对比。</p>
          <div class="import-actions">
            <button class="primary" data-action="choose-file">选择 Excel 工作簿</button>
            <button data-action="demo">打开示例数据体验</button>
          </div>
        </div>
      </section>
      <section class="import-support">
        <h2>支持直接拖拽 .xlsx 到上方卡片</h2>
        <a href="samples/portfolio_cases/文本标注示例.xlsx" download>下载示例表</a>
        <a href="index.html">← 返回启动台</a>
      </section>
      <div class="import-modes" hidden></div>
    </div>`;
    qc?.decorateImport();
  }

  async function importTaskFile(file) {
    if (!file) return;
    try {
      const IO = window.FramewordsIO;
      const loaded = IO ? await IO.fileToWorkbookBytes('text', file) : { bytes: new Uint8Array(await file.arrayBuffer()), fileName: file.name };
      await loadWorkbook(loaded.bytes, loaded.fileName, '');
    } catch (error) {
      toast(`导入失败：${error.message}`);
    }
  }

  async function loadWorkbook(bytes, fileName, base, opts = {}) {
    const isSample = !!opts.isSample || fileName === window.TEXT_SAMPLE?.fileName;
    if (state.workbook && !opts.silent && !state.workbook.isSample && !confirm('打开其他工作簿？当前标注会保存在本机草稿中。')) return;
    if (state.workbook && (state.saveTimer || $('#draft-status').dataset.state === 'error') && !saveDraft()) return;
    $('#draft-status').textContent = '正在读取工作簿…';
    try {
      const workbook = await decodeWorkbook(bytes,fileName,base);
      if (state.saveTimer && !saveDraft()) return;
      if (opts.expectedHash && workbook.hash !== opts.expectedHash) {
        showView('import'); renderImport();
        toast('缓存的工作簿与草稿不匹配，请选择原文件恢复。');
        return;
      }
      workbook.isSample = isSample;
      Object.assign(state,{ workbook, patches:{}, completed:{}, turnSaved:{}, termEdits:{}, customTags:[], deletedTags:[], row:null, turn:1, mappingPreview:null, restoreImportedStatus:true, undo:[], redo:[], listIndex:0 });
      const named = (pattern) => workbook.sheets.find((sheet) => pattern.test(sheet.name))?.name || '';
      state.config = { sheet:'', header:1, fields:{}, turnFields:{}, sheets:{}, rules:named(/规则/), tags:named(/标签/), index:named(/索引|词条/) };
      const draft = readSavedDraft(workbook.hash);
      if (draft?.hash === workbook.hash) { Object.assign(state,{ config:draft.config, patches:draft.patches || {}, completed:draft.completed || {}, turnSaved:draft.turnSaved || {}, termEdits:draft.termEdits || {}, customTags:draft.customTags || [], deletedTags:draft.deletedTags || [], restoreImportedStatus:false }); if (!opts.silent) toast('已匹配同一原文件并恢复草稿。'); }
      else {
        const sheets = dataSheetCandidates();
        for (const s of sheets.slice(1)) activateSheet(s);
        activateSheet(sheets[0] || workbook.sheets[0].name);
      }
      if (!isSample && !QC_MODE) window.FramewordsIO?.saveActiveWorkbook('text', bytes, fileName, workbook.hash);
      $('#list-nav').disabled = false; $('#export-nav').disabled = false;
      if ($('#work-nav')) $('#work-nav').disabled = false;
      $('#draft-status').textContent = isSample && !opts.publishedResults ? '示例体验中 · 点顶栏「导入」载入正式文件' : `已载入 ${fileName}`;
      board.reset?.();
      const hasPrompt = !!(columnOf('prompt',1) || columnOf('response',1));
      const hasEdit = EDIT_ROLES.some(role => columnOf(role,1));
      if (opts.restoreWork && !QC_MODE && hasPrompt && hasEdit && taskRows().length) {
        state.config.confirmed = true;
        if (state.restoreImportedStatus) {
          if (opts.publishedResults) for (const name of confirmedSheets()) withSheet(name, restoreImportedCompletion);
          else restoreImportedCompletion();
          state.restoreImportedStatus = false;
        }
        const resume = readResume();
        if (resume?.sheet && resume.sheet !== state.config.sheet && state.workbook.sheets.some(s => s.name === resume.sheet)) activateSheet(resume.sheet);
        saveDraft();
        const rows = taskRows();
        const row = resume?.row && rows.includes(Number(resume.row)) ? Number(resume.row) : rows.find(item => !state.completed[rowKey(item)]) || rows[0];
        if (opts.expectedHash && row) openRow(row, resume?.turn);
        else showList();
        return;
      }
      if (!QC_MODE && !location.hash && new URLSearchParams(location.search).get('demo') !== '1' && hasPrompt && hasEdit && taskRows().length) {
        confirmMapping(false);
        if (!opts.silent) toast('字段已自动匹配，已进入任务清单（点「导入 → 调整列映射」可核对列）');
      } else {
        showView('mapping'); renderMapping();
      }
    } catch (error) { toast(`无法导入：${error.message}`); $('#draft-status').textContent = '导入失败，请检查文件格式'; }
  }

  // ---------------------------------------------------------------- 数据访问
  const dataSheet = () => state.workbook.sheets.find((sheet) => sheet.name === state.config.sheet);
  const patchKey = (sheet, address) => `${sheet.path}!${address}`;
  const cellValue = (sheet,address) => state.patches[patchKey(sheet,address)]?.value ?? sheet.cells.get(address)?.value ?? '';
  const turnFields = (turn) => turn <= 1 ? state.config.fields : (state.config.turnFields?.[turn] || {});
  const columnOf = (role,turn = state.turn) => (TURN_ROLES.includes(role) ? turnFields(turn)[role] : state.config.fields[role]) || '';
  const fieldAddress = (role,row = state.row,turn = state.turn) => columnOf(role,turn) ? `${columnOf(role,turn)}${row}` : '';
  const valueOf = (role,row = state.row,turn = state.turn) => fieldAddress(role,row,turn) ? String(cellValue(dataSheet(),fieldAddress(role,row,turn))) : '';
  const maxTurns = () => Math.max(1,...Object.keys(state.config.turnFields || {}).map(Number));
  const turnCount = (row) => { let count = 1; for (let turn = 2; turn <= maxTurns(); turn++) if (valueOf('prompt',row,turn).trim() || valueOf('response',row,turn).trim()) count = turn; return count; };
  const turnsOf = (row) => Array.from({length:turnCount(row)},(_,index) => index+1);
  const typeOf = (row) => TYPE_NAMES[turnCount(row) > 1 ? 1 : 0];
  const taskRows = () => dataSheet().rows.filter((row) => row > state.config.header && (valueOf('prompt',row,1).trim() || valueOf('response',row,1).trim()));
  const rowKey = (row = state.row) => `${dataSheet().path}!${row}`;
  const turnKey = (row,turn) => `${rowKey(row)}#${turn}`;
  const rowLabel = (row) => valueOf('id',row) || `第${row}行`;
  const addedRecord = () => undefined; // 文本标注不新增行，保留给共用的质检列代码
  const savedTurns = (row) => turnsOf(row).filter((turn) => state.turnSaved[turnKey(row,turn)] || state.completed[rowKey(row)]).length;
  const statusOf = (row) => state.completed[rowKey(row)] ? '已标注' : savedTurns(row) ? '标注中' : (valueOf('status',row) || '待处理');
  // 可作为数据表的工作表：表头能识别出提问或回答的表。
  function dataSheetCandidates() {
    return state.workbook.sheets.filter((sheet) => { const header = sheet.rows[0]; return header && [...sheet.cells].some(([address,cell]) => Number(address.match(/\d+/)[0]) === header && ['prompt','response'].includes(roleOfHeader(cell.value))); }).map((sheet) => sheet.name);
  }
  function roleOfHeader(label) {
    const text = String(label ?? '').replace(/\s+/g,'');
    return HEADER_PATTERNS.find(([,pattern]) => pattern.test(text))?.[0] || '';
  }

  // 切换数据工作表：每张表各自记住表头行和映射。
  function activateSheet(name) {
    const config = state.config;
    if (config.sheet) config.sheets[config.sheet] = { header:config.header, fields:config.fields, turnFields:config.turnFields, confirmed:!!config.confirmed };
    const saved = config.sheets[name];
    config.sheet = name; state.row = null; state.turn = 1;
    if (saved) Object.assign(config,{ header:saved.header, fields:saved.fields, turnFields:saved.turnFields, confirmed:saved.confirmed });
    else {
      Object.assign(config,{ header:1, confirmed:false });
      autoMapFields();
      if (!QC_MODE && (columnOf('prompt',1) || columnOf('response',1)) && EDIT_ROLES.some(r => columnOf(r,1)) && taskRows().length) config.confirmed = true;
    }
  }
  function withSheet(name, run) {
    const config = state.config;
    if (name === config.sheet) return run();
    const keep = { sheet:config.sheet, header:config.header, fields:config.fields, turnFields:config.turnFields };
    Object.assign(config,{ sheet:name, header:config.sheets[name].header, fields:config.sheets[name].fields, turnFields:config.sheets[name].turnFields });
    try { return run(); } finally { Object.assign(config,keep); }
  }
  const confirmedSheets = () => [...new Set([...(state.config.confirmed ? [state.config.sheet] : []),...Object.keys(state.config.sheets).filter((name) => state.config.sheets[name].confirmed)])].filter((name) => state.workbook.sheets.some((sheet) => sheet.name === name));

  function headerColumns() {
    const sheet = dataSheet(); const columns = new Map();
    for (const [address,cell] of sheet.cells) if (Number(address.match(/\d+/)[0]) === state.config.header) columns.set(address.match(/[A-Z]+/)[0],cell.value);
    for (const patch of Object.values(state.patches)) if (patch.path === sheet.path && Number(patch.address.match(/\d+/)[0]) === state.config.header) columns.set(patch.address.match(/[A-Z]+/)[0],patch.value);
    return [...columns].map(([column,label]) => ({ column, label })).sort((a,b) => columnNumber(a.column)-columnNumber(b.column));
  }
  // 自动映射：从左到右扫描表头，遇到新的“提问”（或同一轮里重复出现的字段）就进入下一轮；表头里带数字（prompt2）时以数字为准。
  function autoMapFields() {
    const config = state.config; config.fields = {}; config.turnFields = {};
    let turn = 0; let seen = new Set();
    for (const column of headerColumns()) {
      const role = roleOfHeader(column.label);
      if (!role) continue;
      if (!TURN_ROLES.includes(role)) { if (!config.fields[role]) config.fields[role] = column.column; continue; }
      const numbered = ['prompt','response'].includes(role) ? Number(String(column.label).replace(/\s+/g,'').match(/^(?:prompt|response|用户提问|模型回答|提问|回答|问题|回复)[_\-]?(\d+)/i)?.[1] || 0) : 0;
      if (numbered) { if (numbered !== turn) { turn = numbered; seen = new Set(); } }
      else if (!turn || seen.has(role) || (role === 'prompt' && seen.size)) { turn += 1; seen = new Set(); }
      seen.add(role);
      setMapping(column.column,role,turn);
    }
  }
  const mappingOf = (column) => {
    for (const role of Object.keys(LABELS)) if (state.config.fields[role] === column) return { role, turn:1 };
    for (const [turn,fields] of Object.entries(state.config.turnFields || {})) for (const role of TURN_ROLES) if (fields[role] === column) return { role, turn:Number(turn) };
    return null;
  };
  function setMapping(column, role, turn = 1) {
    const config = state.config;
    for (const key of Object.keys(config.fields)) if (config.fields[key] === column) delete config.fields[key];
    for (const fields of Object.values(config.turnFields)) for (const key of Object.keys(fields)) if (fields[key] === column) delete fields[key];
    if (role) {
      if (!TURN_ROLES.includes(role) || turn <= 1) config.fields[role] = column;
      else (config.turnFields[turn] ||= {})[role] = column;
    }
    for (const key of Object.keys(config.turnFields)) if (!Object.keys(config.turnFields[key]).length) delete config.turnFields[key];
  }

  // ---------------------------------------------------------------- 字段映射页
  function renderMapping() {
    const sheet = dataSheet();
    const names = state.workbook.sheets.map(item => item.name);
    const columns = headerColumns(), rows = taskRows(), turns = maxTurns();
    const mappings = columns.map(column => ({...column, mapping:mappingOf(column.column)}));
    const unused = mappings.filter(item => !item.mapping).length;
    const checks = [
      ['对话内容', ['prompt','response']],
      ['可填写的标注列', EDIT_ROLES]
    ].map(([label, roles]) => ({label, columns:roles.map(role => columnOf(role,1)).filter(Boolean)}));
    const matched = checks.filter(item => item.columns.length).length;
    const sheetOptions = (selected, optional = false) =>
      (optional ? '<option value="">不使用</option>' : '') + names.map(name => `<option ${name === selected ? 'selected' : ''}>${escapeHtml(name)}</option>`).join('');
    const previewName = names.includes(state.mappingPreview) ? state.mappingPreview : '';
    const sources = [['rules','规则详情表'],['tags','标签体系表'],['index','词条索引表']];
    const controls = document.activeElement?.closest('#mapping-view select,#mapping-view input,#mapping-view button');
    const controlKey = controls?.getAttributeNames().find(key => key.startsWith('data-'));
    const focusSelector = controls?.id ? '#' + CSS.escape(controls.id) : controlKey ? `[${controlKey}="${CSS.escape(controls.getAttribute(controlKey))}"]` : null;
    $('#mapping-view').innerHTML = `
      <header class="preflight-header">
        <div><h1>工作簿预检</h1><p class="muted">${escapeHtml(state.workbook.fileName)} · ${escapeHtml(sheet.name)} · ${rows.length} 个对话 × ${columns.length} 列 · <b>${matched}/2</b> 必填已映射</p></div>
        <div class="preflight-actions">${QC_MODE ? '<button class="primary" data-action="confirm-mapping">确认映射，设置抽检 →</button>' : `<label class="preflight-skip" title="勾选后，下次导入列结构匹配无误的表格时将直接进入标注页"><input type="checkbox" id="auto-skip-preflight" ${(() => { try { return localStorage.getItem('jianji-auto-skip-preflight') === '1' ? 'checked' : ''; } catch { return ''; } })()}>匹配无误时直达标注</label><button data-action="confirm-mapping">打开清单</button><button class="primary" data-action="confirm-start">进入标注 <kbd>↵</kbd></button>`}</div>
      </header>
      <div class="preflight-bar">
        <label>工作表<select id="sheet-select">${sheetOptions(sheet.name)}</select></label>
        <label>表头行<input id="header-row" type="number" min="1" step="1" value="${state.config.header}"></label>
        <span class="bar-spacer"></span><span class="bar-stat">${turns === 1 ? '单轮对话' : `多轮对话 · 最多 <b>${turns}</b> 轮`}</span>
        <span class="bar-stat"><b>${columns.length}</b> 列</span><span class="bar-stat"><b>${unused}</b> 未用</span>
      </div>
      <div class="preflight-body"><div class="preflight-main">
        <section class="col-map" aria-label="列映射"><header class="section-head"><h2>列地图</h2><span class="muted">核对每列的样例、映射字段和所属轮次</span></header>
          ${columns.length ? `<div class="col-grid">${mappings.map(item => mappingCard(item,rows,turns)).join('')}</div>` : '<p class="mapping-message warning">当前行没有表头，请调整表头行。</p>'}
          ${rows.length ? '' : '<p class="mapping-message warning">未找到对话，请核对工作表、表头行和对话内容的映射。</p>'}
        </section>
        <section class="data-preview"><header class="section-head"><h2>${previewName ? `工作表预览 · ${escapeHtml(previewName)}` : '业务预览'}</h2><span class="muted">${previewName ? '原表只读预览' : `前 ${Math.min(5,rows.length)} 条 · 已映射字段`}</span></header>
          <div class="sheet-tabs" role="tablist" aria-label="切换预览工作表">${['',...names].map(name => `<button type="button" role="tab" aria-selected="${previewName === name}" data-preview-sheet="${escapeHtml(name)}">${escapeHtml(name || '映射业务预览')}</button>`).join('')}</div>
          <div class="preview-scroll">${mappingPreviewMarkup(previewName,mappings,rows)}</div>
        </section></div>
        <aside class="preflight-side">
          <section class="side-card"><header><h2>必填检查</h2><span>${matched}/2</span></header>
            <ul class="check-list">${checks.map(item => `<li data-ok="${!!item.columns.length}"><span>${item.label}</span><b>${item.columns.join('、') || '未映射'}</b></li>`).join('')}</ul><button class="tiny" data-action="auto-map">重新自动匹配</button>
          </section>
          <section class="side-card"><header><h2>辅助来源</h2></header>${sources.map(([key,label]) => `<label>${label}<span class="aux-row"><select data-sheet-role="${key}">${sheetOptions(state.config[key],true)}</select><button type="button" class="tiny ghost" data-preview-source="${key}" ${state.config[key] ? '' : 'disabled'}>查看</button></span></label>`).join('')}</section>
          ${dropdownSummaryMarkup()}
          <details class="side-card tag-details"><summary>标签体系</summary>${board.tagCardMarkup()}</details>
        </aside>
      </div>`;
    if (focusSelector) $('#mapping-view').querySelector(focusSelector)?.focus({preventScroll:true});
  }

  function mappingCard({column,label,mapping},rows,turns) {
    const samples = new Set();
    for (const row of rows.slice(0,50)) {
      const value = String(cellValue(dataSheet(),column+row)).trim();
      if (value) samples.add(value);
      if (samples.size === 3) break;
    }
    const sample = [...samples].join(' / ');
    const options = roles => roles.map(role => `<option value="${role}" ${role === mapping?.role ? 'selected' : ''}>${LABELS[role]}</option>`).join('');
    const perTurn = mapping && TURN_ROLES.includes(mapping.role);
    return `<article class="col-card" data-status="${mapping ? 'mapped' : 'unused'}">
      <header><b>${column}</b><span title="${escapeHtml(label)}">${escapeHtml(label || '空表头')}</span></header>
      <p class="col-sample" title="${escapeHtml(sample)}"><i>样例</i>${escapeHtml(sample || '空')}</p>
      <div class="text-map-selects">
        <select data-column-map="${column}" aria-label="${column} 列映射字段"><option value="">不映射</option><optgroup label="每轮字段">${options(TURN_ROLES)}</optgroup><optgroup label="整行字段">${options(Object.keys(LABELS).filter(role => !TURN_ROLES.includes(role)))}</optgroup></select>
        ${perTurn ? `<select data-column-turn="${column}" aria-label="${column} 列所属轮次">${Array.from({length:turns+1},(_,i) => `<option value="${i+1}" ${mapping.turn === i+1 ? 'selected' : ''}>第${i+1}轮</option>`).join('')}</select>` : ''}
      </div>
    </article>`;
  }

  function selectMappingPreview(name, reveal = false) {
    if (name !== '' && !state.workbook.sheets.some(sheet => sheet.name === name)) return;
    state.mappingPreview = name;
    renderMapping();
    if (reveal) $('#mapping-view .data-preview').scrollIntoView({block:'nearest'});
  }

  function mappingPreviewMarkup(name,mappings,rows) {
    const sheet = name ? state.workbook.sheets.find(item => item.name === name) : dataSheet();
    let fields, previewRows;
    if (name) {
      fields = [...new Set([...sheet.cells.keys()].map(address => address.match(/[A-Z]+/)[0]))]
        .sort((a,b) => columnNumber(a)-columnNumber(b)).map(column => ({column,title:column}));
      previewRows = sheet.rows.slice(0,60);
    } else {
      fields = mappings.filter(item => item.mapping).map(({column,mapping}) => ({
        column, title:(maxTurns() > 1 && TURN_ROLES.includes(mapping.role) ? `第${mapping.turn}轮 · ` : '') + LABELS[mapping.role]
      }));
      previewRows = rows.slice(0,5);
    }
    const table = () => fields.length && previewRows.length
      ? `<table class="preview-table"><thead><tr><th scope="col">行</th>${fields.map(field => `<th scope="col">${escapeHtml(field.title)}</th>`).join('')}</tr></thead>
        <tbody>${previewRows.map(row => `<tr><th scope="row">${row}</th>${fields.map(({column}) => {
          const value = escapeHtml(cellValue(sheet,column+row));
          return `<td title="${value}">${value || '—'}</td>`;
        }).join('')}</tr>`).join('')}</tbody></table>`
      : '<p class="mapping-message">没有可预览的数据。</p>';
    if (name && name === state.config.tags) {
      const view = board.mappingTagPreview(table);
      return (view.toggle ? `<div class="mapping-tag-bar">${view.toggle}</div>` : '') + view.body;
    }
    return table();
  }

  function confirmMapping(start = false) {
    if (!columnOf('prompt',1) && !columnOf('response',1)) { window.FramewordsIssues.show({ title:'还没有映射对话内容', intro:'至少要把一列选为“用户提问”或“模型回答”，工作台才知道每行的对话在哪里。', items:[{ title:'第一列', detail:'在列下面的下拉框里选择字段', locate:()=>locateMapping('[data-column-map]') }] }); return; }
    if (!EDIT_ROLES.some((role) => columnOf(role,1))) { window.FramewordsIssues.show({ title:'还没有可填写的标注列', intro:'至少要映射一列标注列（审核结果、错误类型、问题备注或改写回答），标注结果才有地方写回。', items:[{ title:'标注列', detail:'表头一般叫“审核结果”“错误类型”“问题备注”“交付response”', locate:()=>locateMapping('[data-column-map]') }] }); return; }
    if (!taskRows().length) { window.FramewordsIssues.show({ title:'表头行下面没有数据', intro:`当前数据工作表是“${state.config.sheet}”，表头在第 ${state.config.header} 行，下面没有找到带提问或回答的行。`, items:[{ title:'数据工作表', detail:state.config.sheet, locate:()=>locateMapping('#sheet-select') },{ title:'表头行', detail:`第 ${state.config.header} 行`, locate:()=>locateMapping('#header-row') }] }); return; }
    state.config.confirmed = true;
    if (state.restoreImportedStatus || !Object.keys(state.completed).some((key) => key.startsWith(dataSheet().path+'!'))) restoreImportedCompletion();
    state.restoreImportedStatus = false;
    saveDraft();
    if (qc) qc.afterMapping();
    else if (start === true) { const rows = taskRows(); openRow(pendingQueue.first(rows)); }
    else showList();
  }
  // 导入的表里已经标完的对话（每一轮都有审核结果且通过校验）直接算已标注。
  function restoreImportedCompletion() {
    if (!columnOf('verdict',1)) return;
    for (const row of taskRows()) if (!state.completed[rowKey(row)] && turnsOf(row).every((turn) => valueOf('verdict',row,turn).trim()) && !validateRow(row).length) state.completed[rowKey(row)] = true;
  }

  function saveResume() {
    if (!state.workbook || !state.row) return;
    try { localStorage.setItem(RESUME_KEY + ':' + state.workbook.hash, JSON.stringify({ hash:state.workbook.hash, sheet:state.config.sheet, row:state.row, turn:state.turn })); } catch {}
  }
  function readResume() {
    try {
      if (!state.workbook) return null;
      const data = JSON.parse(localStorage.getItem(RESUME_KEY + ':' + state.workbook.hash) || localStorage.getItem(RESUME_KEY) || 'null');
      if (!data || !state.workbook || data.hash !== state.workbook.hash) return null;
      return data;
    } catch { return null; }
  }

  // ---------------------------------------------------------------- 任务列表
  const isRowFlagged = (row = state.row) => !!window.FramewordsIO?.isFlagged(state.workbook?.hash, rowKey(row));
  const filteredRows = () => taskRows().filter((row) => {
    const matchStatus = state.filter === '全部'
      || (state.filter === '存疑' && isRowFlagged(row))
      || (state.filter === '已标注' && !!state.completed[rowKey(row)])
      || (state.filter === '待处理' && !state.completed[rowKey(row)] && !isRowFlagged(row));
    return matchStatus && (state.typeFilter === '全部' || typeOf(row) === state.typeFilter);
  });
  function paintListFocus() {
    const rows = [...document.querySelectorAll('#list-view .task-row')];
    rows.forEach((el, index) => el.classList.toggle('focused', index === state.listIndex));
    rows[state.listIndex]?.scrollIntoView({ block:'nearest' });
  }
  function renderList() {
    const rows = taskRows();
    const done = rows.filter((row) => state.completed[rowKey(row)]).length;
    const flaggedCount = rows.filter((row) => isRowFlagged(row)).length;
    const pendingCount = rows.filter((row) => !state.completed[rowKey(row)] && !isRowFlagged(row)).length;
    const pct = rows.length ? Math.round((done / rows.length) * 100) : 0;
    const candidates = [...new Set([state.config.sheet, ...dataSheetCandidates()])];
    const multi = rows.filter((row) => turnCount(row) > 1).length;
    const visible = filteredRows();
    const resumePoint = readResume();
    const isCompact = state.queueMode === 'table';
    const filterCount = (s) => s === '全部' ? rows.length : s === '待处理' ? pendingCount : s === '存疑' ? flaggedCount : done;

    const cardsHtml = visible.map((row) => {
      const turns = turnCount(row);
      const saved = savedTurns(row);
      const q1 = valueOf('prompt', row, 1).trim();
      const a1 = valueOf('response', row, 1).trim();
      const rw1 = valueOf('rewrite', row, 1).trim();
      const hasRef = turnsOf(row).some((t) => valueOf('reference', row, t).trim());
      const tags = [...new Set(turnsOf(row).flatMap((t) => splitTags(valueOf('tags', row, t))))].slice(0, 4);
      const flagged = isRowFlagged(row);
      const isDone = !!state.completed[rowKey(row)];
      const qLen = q1.replace(/\s+/g, '').length;
      const aLen = a1.replace(/\s+/g, '').length;

      return `<article class="task-row text-task-card" data-row="${row}">
        <header class="text-card-head">
          <div class="text-card-badges">
            <span class="meta-pill id mono">${escapeHtml(rowLabel(row))}</span>
            <span class="task-type-pill" data-tone="${turns > 1 ? 'multi' : 'single'}">${turns > 1 ? `多轮对话 · ${turns}轮` : '单轮对话'}</span>
            <span class="meta-pill">提问 ${qLen} 字 · 回答 ${aLen} 字</span>
            ${hasRef ? '<span class="meta-pill ref">附参考回答</span>' : ''}
            ${turns > 1 ? `<span class="meta-pill">已审 ${saved}/${turns} 轮</span>` : ''}
          </div>
          <div class="text-card-right">
            ${turnsOf(row).some((t) => valueOf('verdict', row, t).trim()) ? `<div class="text-card-verdicts">${turnsOf(row).map((turn) => verdictChip(valueOf('verdict', row, turn), turns > 1 ? turn : 0)).join('')}</div>` : ''}
            ${flagged ? '<span class="status-tag flagged">⚑ 存疑</span>' : `<span class="status-tag ${isDone ? 'done' : ''}">${escapeHtml(statusOf(row))}</span>`}
            <button class="tiny ${isDone ? 'ghost' : 'primary'}" data-row="${row}">${isDone ? '复核 →' : '开始审核 →'}</button>
          </div>
        </header>
        <div class="text-card-qa">
          <div class="qa-line user">
            <span class="qa-role">用户提问</span>
            <p>${escapeHtml(q1 || '（空提问）')}</p>
          </div>
          <div class="qa-line assistant ${rw1 ? 'rewritten' : ''}">
            <span class="qa-role">${rw1 ? '改写回答' : '模型回答'}</span>
            <p>${escapeHtml(rw1 || a1 || '（空回答）')}</p>
          </div>
        </div>
        ${tags.length ? `<footer class="text-card-tags"><span class="muted tiny">问题标签：</span>${tags.map((t) => `<i class="mini-tag">${escapeHtml(t)}</i>`).join('')}</footer>` : ''}
      </article>`;
    }).join('');

    const compactHtml = `<div class="task-table-wrap"><table class="task-table text-task-table"><thead><tr><th>编号</th><th>类型</th><th>首轮提问与回答摘要</th><th>进度</th><th>审核结果</th><th>状态</th><th>操作</th></tr></thead><tbody>${visible.map(row => `<tr class="task-row" data-row="${row}"><td class="mono">${escapeHtml(rowLabel(row))}</td><td><span class="task-type-pill" data-tone="${turnCount(row) > 1 ? 'multi' : 'single'}">${turnCount(row) > 1 ? `多轮·${turnCount(row)}轮` : '单轮'}</span></td><td class="prompt-cell" title="${escapeHtml(valueOf('prompt',row,1))}"><span>${escapeHtml(valueOf('prompt',row,1).slice(0,68))}</span><small>${escapeHtml((valueOf('rewrite',row,1) || valueOf('response',row,1)).slice(0,80))}</small></td><td class="mono">${savedTurns(row)}/${turnCount(row)} 轮</td><td>${turnsOf(row).map(turn => verdictChip(valueOf('verdict',row,turn), turnCount(row) > 1 ? turn : 0)).join('')}</td><td>${isRowFlagged(row) ? '<span class="status-tag flagged">⚑ 存疑</span>' : `<span class="status-tag ${state.completed[rowKey(row)] ? 'done' : ''}">${escapeHtml(statusOf(row))}</span>`}</td><td><button class="tiny" data-row="${row}">审核 →</button></td></tr>`).join('') || '<tr><td colspan="7" class="empty">没有符合筛选的对话。</td></tr>'}</tbody></table></div>`;

    $('#list-view').innerHTML = `
      <header class="page-title list-hero">
        <div>
          <h1>文本对话任务清单</h1>
          <p class="muted">${escapeHtml(state.workbook.fileName)} · 共 <b>${rows.length}</b> 组对话（单轮 ${rows.length - multi} · 多轮 ${multi}）· 已完成 <b>${done}</b> / ${rows.length}（${pct}%）${flaggedCount ? ` · 存疑 ${flaggedCount}` : ''}</p>
        </div>
        <div class="page-title-actions">
          ${resumePoint ? `<button data-action="resume-last">回到上次 · #${resumePoint.row}</button>` : ''}
          <button class="mapping-button" data-action="mapping">列映射</button>
          <button class="primary" data-action="resume">${done >= rows.length && rows.length ? '查看标注 →' : '开始审核 →'}</button>
        </div>
      </header>
      ${candidates.length > 1 ? `<div class="sheet-switch" role="tablist" aria-label="数据工作表">${candidates.map((name) => `<button role="tab" aria-selected="${name === state.config.sheet}" data-switch-sheet="${escapeHtml(name)}">${escapeHtml(name)}${state.config.sheets[name]?.confirmed || name === state.config.sheet ? '' : '<small>未映射</small>'}</button>`).join('')}</div>` : ''}
      <div class="list-kpi-bar"><div class="list-kpi-fill" style="width:${pct}%"></div></div>
      <div class="task-list-top">
        <div class="task-filters">
          ${['全部','待处理','存疑','已标注'].map(status => `<button aria-pressed="${state.filter === status}" data-filter="${status}" class="${state.filter === status ? 'active' : ''}">${status} <em>${filterCount(status)}</em></button>`).join('')}
          <span class="filter-gap"></span>
          ${['全部',...TYPE_NAMES].map(type => `<button aria-pressed="${state.typeFilter === type}" data-type-filter="${type}" class="${state.typeFilter === type ? 'active' : ''}">${type === '全部' ? '全部轮次' : type}</button>`).join('')}
        </div>
        <span class="list-hint"><kbd>↑</kbd><kbd>↓</kbd> 选对话 · <kbd>Enter</kbd> 进入审核</span>
        <div class="queue-views" aria-label="清单视图">
          <button data-queue-mode="cards" aria-pressed="${!isCompact}">问答卡片</button>
          <button data-queue-mode="table" aria-pressed="${isCompact}">紧凑表格</button>
        </div>
      </div>
      ${!visible.length ? '<p class="empty">当前筛选条件下暂无对话任务。</p>' : isCompact ? compactHtml : `<div class="task-queue text-card-queue">${cardsHtml}</div>`}`;

    if (state.listIndex >= visible.length) state.listIndex = Math.max(0, visible.length - 1);
    paintListFocus();
  }
  const verdictClass = (verdict) => !verdict ? 'none' : /舍弃/.test(verdict) ? 'drop' : /不通过/.test(verdict) ? 'fail' : 'pass';
  const verdictChip = (verdict, turnNo = 0) => `<span class="verdict-chip ${verdictClass(verdict)}">${turnNo ? `R${turnNo}:` : ''}${escapeHtml(verdict || '待审')}</span>`;
  function showList() {
    if (!state.workbook) return;
    if (!state.config.confirmed) { showView('mapping'); renderMapping(); return; }
    if (qc) { qc.showList(); return; }
    const returning = state.view === 'work';
    showView('list'); renderList();
    if (returning) {
      const buttons = [...document.querySelectorAll('#list-view [data-row]')];
      const nearest = buttons.find(button => Number(button.dataset.row) >= state.row) || buttons.at(-1);
      nearest?.focus();
    }
  }
  function switchSheet(name) {
    if (name === state.config.sheet) return;
    if (!saveDraft()) return;
    activateSheet(name); if (!QC_MODE && state.config.confirmed) restoreImportedCompletion(); saveDraft();
    if (state.config.confirmed) { if (qc) qc.afterMapping(); else showList(); } else { showView('mapping'); renderMapping(); toast(`“${name}”还没有核对映射，核对后进入标注。`); }
  }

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

  // ---------------------------------------------------------------- 标签体系、下拉
  const tagSystem = window.FramewordsTags.create({ state, $, escapeHtml, toast, auxiliaryRows, cellReadOnly, taskRows, saveDraft,
    fieldAddress:(role,row) => fieldAddress(role,row ?? state.row ?? state.config.header+1), valueOf:(role,row) => valueOf(role,row ?? state.row,row === undefined ? state.turn : 1),
    tagValues:(row) => turnsOf(row).flatMap((turn) => splitTags(valueOf('tags',row,turn))),
    removeTags:(row,values) => { for (const turn of turnsOf(row)) { const current = splitTags(valueOf('tags',row,turn)); if (current.some((value) => values.has(value))) writeCell('tags',row,turn,current.filter((value) => !values.has(value)).join(tagSeparator())); } },
    onTagChange:updateTagFields,
    setField:(role,value) => setField(role,value), sourceDropdown:(role) => sourceDropdown(role), renderEditor:() => renderEditor(), openPanel:() => openTagControls(), openRow:(row) => openRow(row), rowLabel:(row) => `${rowLabel(row)} · ${typeOf(row)}`, needMapping:(title,detail) => needMapping(title,detail) });
  const board = window.FramewordsBoard.create({ state, escapeHtml, labels:LABELS, tagSystem, termChanges:() => termChanges(), dropdownSummary:() => dropdownSummaryMarkup(), rerenderMapping:() => renderMapping(), backLabel:'返回对话任务',
    columnLabel:(column) => { const mapping = mappingOf(column); return mapping ? `${TURN_ROLES.includes(mapping.role) && maxTurns() > 1 ? `第${mapping.turn}轮 ` : ''}${LABELS[mapping.role]}` : ''; },
    foot:'只写入映射的标注列（审核结果、错误类型、问题备注、改写回答等），提问和原回答不改动；不新增行。未保存的对话不会被默默导出。' });
  const splitTags = (value) => String(value || '').split(/[、,，;；]/).map((tag) => tag.trim()).filter(Boolean);
  const renderTags = () => tagSystem.render();
  const tagOptions = () => tagSystem.options();
  const tagSeparator = () => tagSystem.separator();
  const renderCustomTags = () => tagSystem.renderSummary();
  const xlsxContext = () => ({ sheets:state.workbook.sheets, parts:state.workbook.parts });
  const dropdownOf = (column) => column ? window.FramewordsXlsx?.columnDropdown(dataSheet(),column,state.config.header+1,xlsxContext()) || null : null;
  // 错误类型的下拉：当前表第一轮没有时，依次看其他轮、其他已映射的数据表，保证各表用同一套错误类型。
  function sourceDropdown(role) {
    for (let turn = 1; turn <= maxTurns(); turn++) { const found = dropdownOf(columnOf(role,turn)); if (found) return found; }
    for (const name of Object.keys(state.config.sheets)) {
      if (name === state.config.sheet || !state.workbook.sheets.some((sheet) => sheet.name === name)) continue;
      const found = withSheet(name,() => { for (let turn = 1; turn <= maxTurns(); turn++) { const item = dropdownOf(columnOf(role,turn)); if (item) return item; } return null; });
      if (found) return found;
    }
    return null;
  }
  const verdictOptions = () => sourceDropdown('verdict')?.options || DEFAULT_VERDICTS;
  function dropdownSpecs() {
    const specs = [];
    for (let turn = 1; turn <= maxTurns(); turn++) {
      const prefix = maxTurns() > 1 ? `第${turn}轮 ` : '';
      if (columnOf('verdict',turn)) specs.push({ role:'verdict', column:columnOf('verdict',turn), label:prefix+LABELS.verdict, options:verdictOptions(), multi:false });
      if (columnOf('tags',turn) && tagOptions().options.length) specs.push({ role:'tags', column:columnOf('tags',turn), label:prefix+LABELS.tags, options:tagOptions().options, multi:true, rewrite:tagSystem.dropdownRewrite(), separator:tagSeparator() });
    }
    if (state.config.fields.qcResult) specs.push({ role:'qcResult', column:state.config.fields.qcResult, label:LABELS.qcResult, options:['通过','修改后通过','驳回'], multi:false });
    return specs;
  }
  function dropdownSummaryMarkup() {
    if (!state.config.sheet) return '';
    const items = dropdownSpecs().map(spec=>`<li><b>${escapeHtml(spec.label)}</b><span>${spec.column}列 · ${dropdownOf(spec.column) ? '沿用原表下拉' : '导出时生成下拉'} · ${spec.options.length}项</span></li>`);
    return items.length ? `<section class="side-card"><header><h2>下拉选项</h2></header><ul class="dropdown-list">${items.join('')}</ul><p class="side-note">导出 Excel 时保留下拉选项。</p></section>` : '';
  }
  function applyDropdowns(parts) {
    for (const name of confirmedSheets()) withSheet(name,() => {
      const sheet = dataSheet(); const lastRow = Math.max(state.config.header,...sheet.populatedRows);
      window.FramewordsXlsx.ensureDropdowns(parts,{ sheetPath:sheet.path, specs:dropdownSpecs(), firstRow:state.config.header+1, lastRow, lastOriginalRow:lastRow });
    });
  }

  function renderTagControls() {
    const selected = splitTags(valueOf('tags')).length;
    const trigger = $('.tag-system-trigger');
    if (trigger) trigger.textContent = `问题标签${selected ? ` · ${selected}` : ''} ▾`;
    if ($('#tag-system-menu').hidden) return;
    renderCustomTags();
    $('#tag-system-content').innerHTML = renderTags();
  }
  function openTagControls() {
    $('#drawer').hidden = true;
    $('#tag-system-menu').hidden = false;
    renderTagControls();
  }

  const rowNumber = (address) => Number(address.match(/\d+$/)[0]);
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
      const sheetRow = row[0]?.address ? rowNumber(row[0].address) : 0;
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
    const terms = allTerms().slice(0,8);
    host.innerHTML = `<span class="rail-label">提示词条</span>${terms.map(term => `<button class="term-chip" type="button" data-term="${escapeHtml(term.text)}" title="${escapeHtml(term.name ? `${term.name}：${term.text}` : term.text)}（${term.source === 'table' ? '索引表' : '本机快捷'}）">${escapeHtml((term.name || term.text).slice(0,14))}</button>`).join('')}<button class="term-chip manage" type="button" data-action="terms">＋管理</button>`;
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
    </div>`).join('') : '<p class="muted tiny">还没有词条。上面输入一句常用评语回车添加，或点右上角“＋ 写入索引表”。</p>';
  }
  function openTermMenu() {
    renderTermMenu();
    const panel = $('#term-menu');
    if (!panel) return;
    panel.showPopover();
    setTimeout(() => $('#local-term-input')?.focus(), 30);
  }
  function addLocalTerm(text) {
    const value = String(text || '').trim();
    if (!value) return;
    const list = readLocalTerms();
    if (allTerms().some(term => term.text === value)) { toast('这条词条已经存在。'); return; }
    list.unshift(value);
    if (!writeLocalTerms(list)) return;
    renderTermMenu(); renderTermRail();
    toast('已添加快捷评语：' + value.slice(0,20));
  }
  function removeLocalTerm(text) {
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
  function openTermEditor(isNew = false, targetRow = 0) {
    const sheet = state.workbook?.sheets.find(item=>item.name === state.config.index);
    if (!sheet || sheet.protected) { needMapping('还没有可编辑的词条索引表','在映射页右侧“词条索引表”中选择词条所在的工作表（工作表不能受保护），才能新增和编辑词条。'); return; }
    document.querySelectorAll('.popup:popover-open').forEach(p => p.hidePopover());
    const term = isNew ? null : auxiliaryRows('index').slice(1).find(row => rowNumber(row[0].address) === Number(targetRow));
    if (!isNew && !term) return;
    if (term?.some(cell=>sheet.cells.get(cell.address)?.formula)) { toast('此词条包含公式，请在Excel中编辑。'); return; }
    $('#term-dialog').dataset.row = term ? rowNumber(term[0].address) : '';
    $('#term-dialog-title').textContent = isNew ? '新增索引表词条' : '编辑索引表词条';
    $('#term-name').value = term?.[0]?.value || '';
    $('#term-content').value = term?.[1]?.value || '';
    $('#term-dialog').showModal();
  }

  function saveTermEditor() {
    const name = $('#term-name').value.trim(); const content = $('#term-content').value.trim();
    if (!name || !content) return;
    const sheet = state.workbook.sheets.find(item=>item.name === state.config.index);
    const header = auxiliaryRows('index')[0] || [];
    if (header.length < 2) { toast('词条索引表需要名称和内容两列。'); return; }
    const edits = state.termEdits[sheet.path] ||= {};
    const row = Number($('#term-dialog').dataset.row) || Math.max(...sheet.rows,...Object.keys(edits).map(Number))+1;
    const previous = edits[row];
    edits[row] = {...previous,[header[0].address.match(/[A-Z]+/)[0]]:name,[header[1].address.match(/[A-Z]+/)[0]]:content};
    if (!saveDraft()) { if (previous) edits[row] = previous; else delete edits[row]; return; }
    $('#term-dialog').close(); renderTermRail(); renderTermMenu();
    if (!$('#drawer').hidden && $('#index-search')) showDrawer('index',$('#index-search').value);
    toast('词条已保存，将随Excel导出。');
  }

  function termChanges() {
    return Object.entries(state.termEdits).flatMap(([path,rows])=>{
      const sheet = state.workbook.sheets.find(item=>item.path === path);
      return Object.entries(rows).flatMap(([row,columns])=>Object.entries(columns).map(([column,value])=>{
        const original = sheet.rows.includes(Number(row)) ? sheet.cells.get(column+row)?.value ?? '' : null;
        return {sheet:sheet.name,path,sheetData:sheet,row:Number(row),column,address:column+row,value,original:original ?? '新增行',appended:original === null,label:sheet.name === state.config.tags ? '标签体系' : '词条'};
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

  // ---------------------------------------------------------------- 对话视图
  // 改写对比：按字（中文）/词（英文数字）求最长公共子序列，删除标红、新增标绿。
  function diffMarkup(before, after) {
    const tokens = (text) => String(text).match(/[一-鿿]|[A-Za-z0-9]+|\s+|[^\s]/g) || [];
    let a = tokens(before), b = tokens(after);
    let head = 0; while (head < a.length && head < b.length && a[head] === b[head]) head++;
    let tail = 0; while (tail < a.length-head && tail < b.length-head && a[a.length-1-tail] === b[b.length-1-tail]) tail++;
    const prefix = a.slice(0,head).join(''), suffix = tail ? a.slice(a.length-tail).join('') : '';
    a = a.slice(head,a.length-tail); b = b.slice(head,b.length-tail);
    let middle = '';
    const del = (text) => text ? `<del>${escapeHtml(text)}</del>` : '', ins = (text) => text ? `<ins>${escapeHtml(text)}</ins>` : '';
    if (a.length*b.length > 4000000) middle = del(a.join(''))+ins(b.join(''));
    else {
      const width = b.length+1; const table = new Uint16Array((a.length+1)*width);
      for (let i = a.length-1; i >= 0; i--) for (let j = b.length-1; j >= 0; j--) table[i*width+j] = a[i] === b[j] ? table[(i+1)*width+j+1]+1 : Math.max(table[(i+1)*width+j],table[i*width+j+1]);
      let i = 0, j = 0, same = '', removed = '', added = '';
      const flush = () => { middle += del(removed)+ins(added); removed = ''; added = ''; };
      while (i < a.length || j < b.length) {
        if (i < a.length && j < b.length && a[i] === b[j]) { flush(); middle += escapeHtml(a[i]); i++; j++; }
        else if (j < b.length && (i === a.length || table[i*width+j+1] >= table[(i+1)*width+j])) added += b[j++];
        else removed += a[i++];
      }
      flush();
    }
    return escapeHtml(prefix)+middle+escapeHtml(suffix);
  }
  function lineLengthMeta(text) {
    const clean = String(text || '').trim();
    if (!clean) return '0 字';
    const lines = clean.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    if (lines.length <= 1) return `${clean.length} 字`;
    const maxLine = Math.max(...lines.map((l) => l.length));
    return `${clean.length} 字 · ${lines.length} 行 · 最长行 ${maxLine} 字`;
  }

  function chatTagMarkup(row, turn) {
    return splitTags(valueOf('tags',row,turn)).map(tag => `<span class="chat-tag">${escapeHtml(tag)}</span>`).join('');
  }

  function updateTagFields(list) {
    state.errors = state.errors.filter(issue => issue.role !== 'tags' || issue.turn !== state.turn);
    if (list) {
      list.classList.remove('invalid');
      const field = list.closest('.excel-field');
      field?.querySelector('.field-error')?.remove();
      const address = fieldAddress('tags');
      field?.classList.toggle('changed', !!state.patches[patchKey(dataSheet(), address)]);
    }
    const header = $('#chat-view .chat-turn.active > header');
    if (header) {
      header.querySelectorAll('.chat-tag,.chat-saved').forEach(node => node.remove());
      header.insertAdjacentHTML('beforeend', chatTagMarkup(state.row,state.turn));
    }
    const tab = $(`#record-strip [data-turn="${state.turn}"]`);
    if (tab) tab.textContent = `第${state.turn}轮`;
    updateStatus();
  }

  function renderConversation() {
    const row = state.row;
    $('#media-name').textContent = `${rowLabel(row)} · ${typeOf(row)}`;
    const multi = turnCount(row) > 1;
    const host = $('#chat-view');
    const record = state.workbook.hash + ':' + rowKey(row);
    const sameRecord = host.dataset.record === record;
    const scrollTop = sameRecord ? host.scrollTop : 0;
    const collapsedRefs = new Set(sameRecord ? [...host.querySelectorAll('details.ref:not([open])')].map(element => Number(element.closest('.chat-turn').dataset.turn)) : []);
    host.dataset.record = record;
    host.style.setProperty('--chat-font',`${state.fontSize}px`);
    host.innerHTML = turnsOf(row).map((turn) => {
      const response = valueOf('response',row,turn), rewrite = valueOf('rewrite',row,turn), reference = valueOf('reference',row,turn), verdict = valueOf('verdict',row,turn);
      const showRewrite = rewrite.trim() && rewrite.trim() !== response.trim();
      return `<section class="chat-turn ${turn === state.turn ? 'active' : ''}" data-turn="${turn}" ${multi ? 'tabindex="0"' : ''}>
        <header><b>${multi ? `第 ${turn} 轮` : '对话'}</b>${verdictChip(verdict)}${chatTagMarkup(row,turn)}${state.turnSaved[turnKey(row,turn)] || state.completed[rowKey(row)] ? '<span class="chat-saved">已保存</span>' : ''}</header>
        ${columnOf('prompt',turn) ? `<div class="bubble user"><span class="who">用户</span><div class="text">${escapeHtml(valueOf('prompt',row,turn)) || '<i>（空）</i>'}</div></div>` : ''}
        ${columnOf('response',turn) ? `<div class="bubble bot"><span class="who">模型回答<small>${lineLengthMeta(response)}</small></span><div class="text" data-quote-source="模型回答">${escapeHtml(response) || '<i>（空）</i>'}</div></div>` : ''}
        ${showRewrite ? `<div class="bubble rewrite"><span class="who">改写后<small>${lineLengthMeta(rewrite)}${state.showDiff ? ' · 红删绿增' : ''}</small></span><div class="text">${state.showDiff ? diffMarkup(response,rewrite) : escapeHtml(rewrite)}</div></div>` : ''}
        ${reference.trim() ? `<details class="bubble ref" ${collapsedRefs.has(turn) ? '' : 'open'}><summary><span class="who">参考回答<small>${lineLengthMeta(reference)}</small></span></summary><div class="text" data-quote-source="参考回答">${escapeHtml(reference)}</div></details>` : ''}
      </section>`;
    }).join('');
    host.scrollTop = scrollTop;
    $('#diff-toggle').setAttribute('aria-pressed',String(state.showDiff));
    $('#diff-toggle').classList.toggle('active',state.showDiff);
    $('#turn-info').textContent = multi ? `第 ${state.turn} / ${turnCount(row)} 轮` : '单轮对话';
    $('#chat-controls [data-action="prev-turn"]').disabled = !multi || state.turn <= 1;
    $('#chat-controls [data-action="next-turn"]').disabled = !multi || state.turn >= turnCount(row);
  }
  function scrollToTurn() {
    const host = $('#chat-view');
    const turn = host.querySelector('.chat-turn.active');
    if (turn) host.scrollTop += turn.getBoundingClientRect().top - host.getBoundingClientRect().top;
  }
  // 把对话里选中的文字引用到问题备注
  function quoteSelection() {
    const selection = window.getSelection(); const text = String(selection).trim();
    const turnNode = selection.anchorNode?.parentElement?.closest('.chat-turn');
    if (!text || !turnNode) { toast('先在对话里用鼠标选中一段文字，再点“引用到问题备注”。'); return; }
    const turn = Number(turnNode.dataset.turn);
    const address = fieldAddress('note',state.row,turn);
    if (!address || cellReadOnly(address)) { needMapping('还没有映射问题备注列','在映射页把问题备注（或“不通过详细原因”）所在的列选为“问题备注”，才能引用文字。'); return; }
    if (turn !== state.turn) openTurn(turn);
    const scroll = $('#chat-view').parentElement;
    const currentPosition = scroll.scrollTop;
    const current = valueOf('note');
    setField('note',`${current}${current && !/\n$/.test(current) ? '\n' : ''}「${text.slice(0,300)}」`);
    selection.removeAllRanges();
    renderConversation(); renderEditor();
    scroll.scrollTop = currentPosition;
    requestAnimationFrame(() => { const field = $('[data-field="note"]'); field?.focus(); field?.setSelectionRange(field.value.length,field.value.length); });
    toast('已引用到问题备注，可以在后面补充说明。');
  }

  function positionQuoteButton() {
    const button = $('#quote-near-selection');
    const selection = window.getSelection();
    const chat = $('#chat-view');
    const inside = selection?.anchorNode?.parentElement?.closest('.chat-turn');
    if (state.view !== 'work' || !inside || !chat.contains(inside) || !selection.toString().trim()) { button.hidden = true; return; }
    const rect = selection.getRangeAt(0).getBoundingClientRect();
    const bounds = chat.parentElement.getBoundingClientRect();
    if (rect.bottom < bounds.top || rect.top > bounds.bottom) { button.hidden = true; return; }
    button.hidden = false;
    button.style.left = `${Math.max(bounds.left+4, Math.min(rect.left,bounds.right-button.offsetWidth-4))}px`;
    button.style.top = `${Math.max(bounds.top, Math.min(rect.bottom+5,bounds.bottom-button.offsetHeight))}px`;
  }

  // ---------------------------------------------------------------- 编辑区
  function fieldMarkup(role, { rows = 3, placeholder = '', input = false, compact = false } = {}) {
    const address = fieldAddress(role);
    if (!address) return '';
    const value = valueOf(role);
    const error = state.errors.find((issue) => issue.role === role && (issue.turn ?? state.turn) === state.turn);
    const changed = !!state.patches[patchKey(dataSheet(),address)];
    const attrs = `data-field="${role}" id="edit-${role}" class="${error ? 'invalid' : ''}" aria-invalid="${!!error}" placeholder="${escapeHtml(placeholder)}"`;
    const control = cellReadOnly(address) ? `<span class="field-readonly">${escapeHtml(value)}（公式、合并或受保护单元格，只读）</span>` : input ? `<input ${attrs} value="${escapeHtml(value)}">` : `<textarea ${attrs} rows="${rows}">${escapeHtml(value)}</textarea>`;
    return `<div class="excel-field ${changed ? 'changed' : ''}${compact ? ' compact-optional' : ''}"><label for="edit-${role}">${LABELS[role]}${changed ? ' <span class="badge-changed">已修改</span>' : ''}<span class="cell-origin">${address}</span></label>${control}${error ? `<span class="field-error">⚠ ${escapeHtml(error.message)}</span>` : ''}</div>`;
  }
  function verdictMarkup() {
    const address = fieldAddress('verdict');
    if (!address) return '';
    const value = valueOf('verdict'); const error = state.errors.find((issue) => issue.role === 'verdict' && issue.turn === state.turn);
    const options = [...new Set([...verdictOptions(),...(value ? [value] : [])])];
    const changed = !!state.patches[patchKey(dataSheet(),address)];
    return `<div class="excel-field ${changed ? 'changed' : ''}"><label>${LABELS.verdict}${changed ? ' <span class="badge-changed">已修改</span>' : ''}<span class="cell-origin">${address}</span></label><div class="verdict-buttons ${error ? 'invalid' : ''}" data-field="verdict" role="radiogroup" aria-label="审核结果">${options.map((option,index) => `<button type="button" role="radio" aria-checked="${option === value}" class="verdict-option ${verdictClass(option)} ${option === value ? 'chosen' : ''}" data-verdict="${escapeHtml(option)}" ${cellReadOnly(address) ? 'disabled' : ''}><kbd>${index+1}</kbd>${escapeHtml(option)}</button>`).join('')}</div>${error ? `<span class="field-error">⚠ ${escapeHtml(error.message)}</span>` : ''}</div>`;
  }
  function syncFlagButton() {
    const btn = $('#flag-btn');
    if (!btn || !state.workbook || !state.row) return;
    const on = isRowFlagged();
    btn.classList.toggle('flagged', on);
    btn.textContent = on ? '⚑ 已存疑' : '⚑ 存疑';
  }
  const flow = window.FramewordsFlow;
  const pendingQueue = flow.queue(state, taskRows, rowKey, null);
  flow.bind(QC_MODE, () => {
    if (state.view !== 'work' || !state.row) return;
    if (qc) { qc.jumpPending(); return; }
    const nextTurn = nextPendingTurn();
    if (nextTurn && !isRowFlagged()) { if (saveDraft()) openTurn(nextTurn); return; }
    const next = pendingQueue.next();
    if (next !== undefined) { openRow(next); return; }
    toast(pendingQueue.hasFlags() ? '没有其他待标任务，清单中还有存疑项。' : '没有其他待标任务。');
  });

  function showFlagged() {
    state.filter = '存疑';
    state.listIndex = 0;
    state.typeFilter = '全部';
    showList();
    toast('请复核存疑任务，确认保存后会取消该条存疑。');
  }

  function toggleRowFlag() {
    if (qc || !state.workbook || !state.row || !window.FramewordsIO) return;
    if (!saveDraft()) return;
    const flagged = window.FramewordsIO.toggleFlag(state.workbook.hash, rowKey());
    syncFlagButton();
    renderWorkHeader();
    if (flagged) {
      const next = pendingQueue.next();
      if (next === undefined) { showFlagged(); return; }
      openRow(next);
      toast('已存疑，进入下一条待标任务。');
    } else {
      toast('已取消存疑标记。');
    }
  }
  function tagsFieldMarkup() {
    const address = fieldAddress('tags');
    if (!address) return '';
    const error = state.errors.find((issue) => issue.role === 'tags' && issue.turn === state.turn);
    const changed = !!state.patches[patchKey(dataSheet(),address)];
    return `<div class="excel-field ${changed ? 'changed' : ''}">${tagSystem.quickMarkup({ label: LABELS.tags, error: error?.message || '' })}</div>`;
  }
  function renderEditor() {
    const row = state.row; const multi = turnCount(row) > 1;
    $('#editor-title').textContent = multi ? `第 ${state.turn} 轮审核` : '对话审核';

    const verdict = valueOf('verdict');
    const passing = verdict === '通过';
    const needsRewrite = /改写/.test(verdict), dropped = /舍弃/.test(verdict);
    const turnPills = multi ? `<div class="turn-pills" role="tablist" aria-label="选择轮次">${turnsOf(row).map((turn) => `<button role="tab" aria-selected="${turn === state.turn}" data-turn="${turn}" class="${verdictClass(valueOf('verdict',row,turn))}">第${turn}轮${state.turnSaved[turnKey(row,turn)] || state.completed[rowKey(row)] ? ' ✓' : ''}</button>`).join('')}</div>` : '';
    const rewriteVal = valueOf('rewrite');
    const rewriteTools = fieldAddress('rewrite') && !cellReadOnly(fieldAddress('rewrite')) ? `<div class="rewrite-tools"><button type="button" data-action="rewrite-from-response" title="把原回答复制到改写框，在此基础上修改">以原回答为底稿</button>${valueOf('reference').trim() ? '<button type="button" data-action="rewrite-from-reference" title="把参考回答复制到改写框">以参考回答为底稿</button>' : ''}<span id="rewrite-char-meta">${lineLengthMeta(rewriteVal)}</span></div>` : '';
    const rowFields = `${fieldMarkup('remark',{rows:1,compact:!valueOf('remark').trim(),placeholder:'整条对话备注（选填）'})}${valueOf('annotator').trim() ? fieldMarkup('annotator',{input:true,placeholder:'标注人'}) : ''}`;
    $('#record-strip').innerHTML = turnPills;
    $('#record-strip').hidden = !multi;
    $('#editor-content').innerHTML = `<div id="record-edit-anchor">${verdictMarkup()}${tagsFieldMarkup()}${fieldMarkup('note',{rows:passing && !valueOf('note').trim() ? 1 : 2,compact:passing && !valueOf('note').trim(),placeholder:passing ? '通过时免填问题备注（可选补充）' : '写明问题位置与原因；选中左侧文字点「❝ 划词引用」或按 Q 自动带入'})}<div class="term-rail" id="term-rail"></div>${dropped || valueOf('discard') ? fieldMarkup('discard',{rows:2,placeholder:'舍弃时填写原因'}) : ''}${fieldMarkup('source',{rows:1,compact:!valueOf('source').trim(),placeholder:'核验来源链接（选填，一行一个）'})}${needsRewrite || rewriteVal ? `${fieldMarkup('rewrite',{rows:6,placeholder:'改写后的完整回答'})}${rewriteTools}` : ''}${EDIT_ROLES.some((role) => fieldAddress(role)) ? '' : '<p class="unavailable">这一轮还没有映射标注列，请在映射页指定。</p>'}${rowFields}</div>`;
    renderRecordActions(); renderTagControls(); renderTermRail(); syncFlagButton();
    qc?.decorateEditor();
    live?.decorateEditor();
  }
  function updateRecordSaveStatus() {
    if (state.row && !qc) window.FramewordsIO.updateRecordStatus(!!(state.turnSaved[turnKey(state.row,state.turn)] || state.completed[rowKey()]), !!state.errors.length);
  }

  function renderRecordActions() {
    if (qc) { qc.renderActions(); return; }
    const row = state.row; const multi = turnCount(row) > 1;
    const last = state.turn >= turnCount(row);
    $('#insp-foot').innerHTML = `<span class="record-save-state" role="status"><i></i><span id="record-save-text"></span></span><span class="top-spacer"></span><button class="tiny" data-action="validate" id="validation-count">检查</button><button class="primary" data-action="save-record" title="Ctrl+Enter">${multi && !last ? '保存并下一轮' : '保存并下一条'} <kbd>${flow.saveKeys}</kbd></button>`;
    updateRecordSaveStatus();
  }

  // 质检模式下只列出抽检范围内的对话。
  const navRows = () => taskRows().filter((row) => !qc || qc.isSampled(row));
  function renderWorkHeader() {
    const row = state.row;
    $('#task-heading').innerHTML = `<strong>${escapeHtml(rowLabel(row))}</strong>${qc ? qc.statusTag(row) : `<span class="status-tag ${state.completed[rowKey(row)] ? 'done' : ''}">${escapeHtml(statusOf(row))}</span>`}`;
    $('#annotation-header-selector').innerHTML = `<div class="annotation-selector"><select class="video-switch" id="annotation-select" aria-label="选择对话">${navRows().map((item) => `<option value="${item}" ${item === row ? 'selected' : ''}>${qc ? qc.optionPrefix(item) : state.completed[rowKey(item)] ? '✓ ' : ''}${escapeHtml(rowLabel(item))} · ${turnCount(item) > 1 ? `多轮${turnCount(item)}` : '单轮'}</option>`).join('')}</select><button class="icon" data-action="prev-row" aria-label="上一个对话">‹</button><button class="icon" data-action="next-row" title="下一个对话" aria-label="下一个对话">›</button></div>`;
    if (!qc) {
      const done = savedTurns(row), total = turnCount(row);
      $('#wb-progress-text').textContent = `${done} / ${total} 轮已保存`;
      $('#wb-progress-bar').style.width = `${done/total*100}%`;
    }

    const count = (role) => turnsOf(row).reduce((sum,turn) => sum+valueOf(role,row,turn).length,0);
    const facts = [['编号',rowLabel(row)],['类型',typeOf(row)],['轮数',`${turnCount(row)} 轮`],['提问字数',`${count('prompt')}`],['回答字数',`${count('response')}`],['数据表',state.config.sheet],['原表位置',`第${row}行`]];
    $('#video-facts').innerHTML = facts.map(([label,value])=>`<div class="video-fact"><span>${label}</span><strong>${escapeHtml(value)}</strong></div>`).join('');
    renderRecordActions();
    $('#wb-body').style.setProperty('--inspector-width',`${state.localWidth}px`);
  }
  function updateStatus() {
    updateRecordSaveStatus();
    $('#selection-status').textContent = `原表第 ${state.row} 行 · ${typeOf(state.row)}${turnCount(state.row) > 1 ? ` · 第 ${state.turn} 轮` : ''}`;
    if (!$('#validation-count')) return;
    $('#validation-count').textContent = state.errors.length ? `⚠ ${state.errors.length} 项待修复` : '检查本条';
    $('#validation-count').classList.toggle('has-errors',!!state.errors.length);
  }
  function openRow(row, turn) {
    if (state.row && !saveDraft()) return;
    row = Number(row);
    if (!taskRows().includes(row)) return;
    const firstOpen = turnsOf(row).find((item) => !state.turnSaved[turnKey(row,item)] && !state.completed[rowKey(row)]);
    state.turn = Math.min(turnCount(row),Math.max(1,Number(turn) || (state.row === row ? state.turn : firstOpen || 1)));
    state.row = row; state.errors = []; state.focusedField = null;
    showView('work'); renderWorkHeader(); renderConversation(); renderEditor(); updateStatus(); $('#insp-body').scrollTop = 0; $('#tag-system-menu').hidden = true;
    saveResume();
    requestAnimationFrame(scrollToTurn);
    live?.moved();
  }
  function openTurn(turn) {
    if (!state.row) return;
    state.turn = Math.min(turnCount(state.row),Math.max(1,Number(turn))); state.errors = [];
    saveResume();
    renderWorkHeader(); renderConversation(); renderEditor(); updateStatus(); scrollToTurn();
  }
  function stepRow(offset) {
    const rows = navRows(); const next = rows[rows.indexOf(state.row)+offset];
    if (next !== undefined) openRow(next,1); else toast(offset > 0 ? '已经是最后一个对话。' : '已经是第一个对话。');
  }

  // ---------------------------------------------------------------- 写入与校验
  // 只写单元格，不改变保存状态（质检列、批量整理标签用）。
  function writeCell(role,row,turn,value) {
    const address = fieldAddress(role,row,turn);
    if (!address || cellReadOnly(address)) return false;
    const sheet = dataSheet(); const original = String(sheet.cells.get(address)?.value ?? ''); const key = patchKey(sheet,address);
    if (String(value) === original) delete state.patches[key];
    else state.patches[key] = { sheet:state.config.sheet, path:sheet.path, address, value:String(value), type:'inlineStr', original, role, turn, label:`${maxTurns() > 1 && TURN_ROLES.includes(role) ? `第${turn}轮 ` : ''}${LABELS[role]}` };
    return true;
  }
  function pushUndo(entry) {
    state.undo.push(entry);
    if (state.undo.length > 80) state.undo.shift();
    state.redo.length = 0;
  }
  function applyUndo(entry, side) {
    if (entry.sheet && entry.sheet !== state.config.sheet) activateSheet(entry.sheet);
    if (!taskRows().includes(entry.row)) return;
    if (state.row !== entry.row || state.turn !== entry.turn) openRow(entry.row, entry.turn);
    state.undoLock = true;
    try { setField(entry.role, entry[side], entry.row, entry.turn); }
    finally { state.undoLock = false; }
    renderConversation(); renderEditor(); updateStatus();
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
  function inheritPrevious() {
    let srcRow = state.row, srcTurn = state.turn - 1, label = '上一轮';
    if (srcTurn < 1) {
      const rows = navRows();
      const idx = rows.indexOf(state.row);
      if (idx <= 0) { toast('这是第一条对话，没有可复用的上一条。'); return; }
      srcRow = rows[idx - 1];
      srcTurn = turnCount(srcRow);
      label = `上一条（${rowLabel(srcRow)}）`;
    }
    const prevVerdict = valueOf('verdict', srcRow, srcTurn).trim();
    const prevTags = valueOf('tags', srcRow, srcTurn).trim();
    if (!prevVerdict && !prevTags) { toast(`${label}尚未填写审核结果或错误类型。`); return; }
    let changed = false;
    if (prevVerdict && fieldAddress('verdict') && !cellReadOnly(fieldAddress('verdict'))) { setField('verdict', prevVerdict); changed = true; }
    if (prevTags && fieldAddress('tags') && !cellReadOnly(fieldAddress('tags'))) { setField('tags', prevTags); changed = true; }
    if (!changed) { toast('当前字段只读或未映射，无法复用。'); return; }
    state.errors = [];
    renderConversation(); renderEditor(); updateStatus();
    toast(`已复用${label}的审核结论${prevTags ? '与错误类型' : ''}。`);
  }

  function setField(role,value,row = state.row,turn = state.turn) {
    const before = valueOf(role,row,turn);
    if (before === String(value)) return;
    if (!writeCell(role,row,turn,value)) return;
    if (!state.undoLock && role !== 'status') pushUndo({ sheet:state.config.sheet, row, turn, role, before, after:String(value) });
    const wasComplete = !!state.completed[rowKey(row)];
    const wasSaved = wasComplete || !!state.turnSaved[turnKey(row,turn)];
    if (wasComplete) {
      for (const other of turnsOf(row)) state.turnSaved[turnKey(row,other)] = true;
      delete state.completed[rowKey(row)];
    }
    delete state.turnSaved[turnKey(row,turn)];
    if (wasSaved && row === state.row) renderWorkHeader();
    scheduleSave();
  }
  function validateTurn(row,turn) {
    const issues = [];
    const add = (role,message) => issues.push({ role, message:`${turnCount(row) > 1 ? `第${turn}轮 · ` : ''}${message}`, row, turn });
    const value = (role) => valueOf(role,row,turn).trim();
    const verdict = value('verdict');
    if (columnOf('verdict',turn) && !verdict) add('verdict','还没有选择审核结果');
    const failing = /不通过/.test(verdict), dropped = /舍弃/.test(verdict), rewriting = /改写/.test(verdict);
    if (failing && columnOf('tags',turn) && !value('tags')) add('tags','不通过时需要选择错误类型');
    if (rewriting && columnOf('rewrite',turn)) {
      if (!value('rewrite')) add('rewrite','审核结果为改写时需要填写改写后的回答');
      else if (value('rewrite') === value('response')) add('rewrite','改写后的回答与原回答完全相同');
    }
    if (dropped && columnOf('discard',turn) && !value('discard')) add('discard','舍弃时需要填写舍弃原因');
    if (!columnOf('verdict',turn) && !EDIT_ROLES.some((role) => value(role))) add(EDIT_ROLES.find((role) => columnOf(role,turn)) || 'note','这一轮还没有填写标注');
    return issues;
  }
  const validateRow = (row = state.row) => turnsOf(row).flatMap((turn) => validateTurn(row,turn));

  function showDrawer(kind, query = '') {
    state.drawer = kind;
    $('#drawer').hidden = false;
    const header = `<div class="drawer-header"><h2>${{rules:'标注规则',index:'词条索引',source:'原表字段',validation:'本条校验',shortcuts:'快捷键'}[kind]}</h2><button data-action="close-drawer">关闭</button></div>`;
    let content = '';
    if (kind === 'rules') {
      const rows = auxiliaryRows('rules');
      const fallbackRules = `<details class="rule-card" open><summary>T01 · 事实准确性与幻觉核验</summary><p>核查客观事实、计算与引用是否准确，有误时选“不通过-改写”并勾选问题标签。</p></details><details class="rule-card"><summary>T02 · 指令遵循与字数约束</summary><p>严格核对提问中的条数、每条字数上限、输出格式与语气限制。</p></details><details class="rule-card"><summary>T03 · 舍弃标准</summary><p>提问乱码、语义残缺或违规诱导时直接选“舍弃”并写明舍弃原因。</p></details>`;
      content = `<p class="muted">来源：${escapeHtml(state.config.rules || '工作台标准对话审核规范')} · 快捷键 R 随时开关</p>${rows.slice(1).map((row,index) => `<details class="rule-card" ${index === 0 ? 'open' : ''}><summary>${escapeHtml(row[0]?.value || `规则${index+1}`)}${row[1]?.value ? ` · ${escapeHtml(String(row[1].value).slice(0,30))}` : ''}</summary>${row.map((cell,col) => `<p><strong>${escapeHtml(rows[0][col]?.value || '')}</strong>：${escapeHtml(cell.value)}</p>`).join('')}</details>`).join('') || fallbackRules}`;
    }
    if (kind === 'index') {
      const rows = auxiliaryRows('index').slice(1).filter((row) => row.some((cell) => String(cell.value).includes(query)));
      content = `<p class="muted">来源：${escapeHtml(state.config.index || '未指定索引表')} · 点击插入到问题备注（或当前输入框）</p><div class="index-entry-actions"><button class="tiny primary" data-action="new-term">＋ 新增词条</button></div><input class="drawer-search" id="index-search" placeholder="搜索词条" value="${escapeHtml(query)}">${rows.map((row) => { const rNum = row[0]?.address ? rowNumber(row[0].address) : 0; return `<div class="index-entry"><h4>${escapeHtml(row[0]?.value)}</h4><p>${escapeHtml(row[1]?.value || '')}</p><div class="index-entry-actions"><button class="tiny" data-insert="${escapeHtml(row[1]?.value || row[0]?.value || '')}">插入</button>${rNum ? `<button class="tiny ghost" type="button" data-sheet-term-edit="${rNum}">✎ 编辑</button>` : ''}</div></div>`; }).join('') || '<p class="muted">暂无匹配词条。</p>'}`;
    }
    if (kind === 'source') content = `<div class="rule-card"><strong>对话统计</strong><div class="facts-inline">${$('#video-facts')?.innerHTML || ''}</div></div><p class="muted">${escapeHtml(state.config.sheet)} · 第${state.row}行。未映射的列只读，不改变原表内容。</p>${headerColumns().map((column) => { const mapping = mappingOf(column.column); return `<div class="rule-card"><strong>${column.column}${state.row} · ${escapeHtml(String(column.label).replace(/\s+/g,' '))}${mapping ? ` <em class="source-role">${TURN_ROLES.includes(mapping.role) && maxTurns() > 1 ? `第${mapping.turn}轮 ` : ''}${LABELS[mapping.role]}</em>` : ''}</strong><p>${escapeHtml(String(cellValue(dataSheet(),`${column.column}${state.row}`)).slice(0,400)) || '（空）'}</p></div>`; }).join('')}`;
    if (kind === 'validation') content = state.errors.length ? state.errors.map((issue) => `<button class="validation-item" data-error-role="${issue.role}" data-error-turn="${issue.turn}">⚠ ${escapeHtml(issue.message)}<small>第${issue.row}行 · ${LABELS[issue.role]}</small></button>`).join('') : '<p class="success">✓ 本条确定性校验通过。审核结论是否合理仍按规则人工判断。</p>';
    if (kind === 'shortcuts') content = `<table class="shortcut-table">${[['1 / 2 / 3','选择审核结果（按按钮上的数字）'],['Shift + 1–9','选择对应编号的问题标签'],['Q','将左侧选中的对话文字一键引用到问题备注'],['[ / ]','多轮切换上/下一轮；单轮切换上/下一条'],['Ctrl + Z / Y','撤销 / 重做最近修改'],['Alt + N',qc ? '保留草稿，跳到下一待审' : '保留草稿，跳到下一待标'],['Ctrl + S',qc ? '仅保存质检草稿' : '仅保存当前轮（不跳转）'],['Ctrl + Enter',qc ? '提交判定并进入下一待审' : '保存并进入下一轮 / 下一条'],['Alt + ↑ / ↓','切换上一个、下一个对话'],['F','专注极简模式']].map(([key,text])=>`<tr><th><kbd>${key}</kbd></th><td>${text}</td></tr>`).join('')}</table><p class="muted">在输入框内打字时单字母/数字键不触发。</p>`;
    $('#drawer').innerHTML = header + content;
  }

  function nextPendingTurn() {
    const row = state.row;
    if (state.completed[rowKey(row)]) return;
    const turns = turnsOf(row);
    return [...turns.slice(state.turn), ...turns.slice(0,state.turn-1)].find(turn => !state.turnSaved[turnKey(row,turn)]);
  }

  function saveTurnOnly() {
    const row = state.row;
    if (qc) { qc.saveOnly(); return false; }
    state.errors = validateTurn(row,state.turn);
    if (state.errors.length) { renderEditor(); updateStatus(); toast(state.errors[0].message+'。'); flow.locate($(`[data-field="${state.errors[0].role}"]`)); return false; }
    state.turnSaved[turnKey(row,state.turn)] = true;
    if (turnsOf(row).every((turn) => state.turnSaved[turnKey(row,turn)])) finishRow(row);
    if (!saveDraft()) return false;
    pendingQueue.resolve(); syncFlagButton();
    renderWorkHeader(); renderConversation(); renderEditor();
    toast('当前轮已保存。');
    return true;
  }

  // 保存当前轮并前进：下一轮未保存 → 本对话其他未保存的轮 → 下一个未完成的对话。
  function completeRow() {
    const row = state.row;
    if (qc) { qc.submit(); return; }
    state.errors = validateTurn(row,state.turn);
    if (state.errors.length) { renderEditor(); updateStatus(); toast(state.errors[0].message+'。'); flow.locate($(`[data-field="${state.errors[0].role}"]`)); return; }
    state.turnSaved[turnKey(row,state.turn)] = true;
    if (turnsOf(row).every((turn) => state.turnSaved[turnKey(row,turn)])) finishRow(row);
    if (!saveDraft()) return;
    pendingQueue.resolve(); syncFlagButton();
    const nextTurn = nextPendingTurn();
    if (nextTurn) { openTurn(nextTurn); toast(`已保存，进入第 ${nextTurn} 轮。`); return; }
    advanceRow('已保存');
  }
  function finishRow(row) {
    state.completed[rowKey(row)] = true;
    for (const turn of turnsOf(row)) state.turnSaved[turnKey(row,turn)] = true;
    if (columnOf('status') && valueOf('status',row) !== '已标注') writeCell('status',row,1,'已标注');
    const name = (() => { try { return localStorage.getItem('framewords-annotator-name') || ''; } catch { return ''; } })();
    if (name && columnOf('annotator') && !valueOf('annotator',row).trim()) writeCell('annotator',row,1,name);
  }
  function advanceRow(prefix) {
    const next = pendingQueue.next();
    if (next === undefined && pendingQueue.hasFlags()) { showFlagged(); return; }
    if (next !== undefined) { openRow(next); toast(`${prefix}，进入下一个对话（${rowLabel(next)}）。`); return; }
    openExport('全部对话已标注，已进入回写预览，确认后点“导出 Excel”。');
  }
  function completeGroup() {
    const row = state.row;
    const issues = validateRow(row);
    if (issues.length) { showRowIssues('完成当前对话前，还有内容需要处理',[{ row, sheet:state.config.sheet, errors:issues }]); return; }
    finishRow(row);
    if (!saveDraft()) return;
    pendingQueue.resolve(); syncFlagButton();
    advanceRow('当前对话已完成');
  }
  function openExport(message) {
    if (qc) qc.showReport(); else { showView('preview'); renderPreview(); }
    window.scrollTo({top:0}); if (message) toast(message,{duration:6000});
  }
  function clearTurn() {
    const filled = EDIT_ROLES.filter((role) => valueOf(role).trim() && !cellReadOnly(fieldAddress(role)));
    if (!filled.length) { toast('这一轮还没有填写内容。'); return; }
    if (!confirm(`清空这一轮填写的 ${filled.map((role) => LABELS[role]).join('、')}？`)) return;
    for (const role of filled) setField(role,'');
    saveDraft(); state.errors = []; renderConversation(); renderEditor(); updateStatus();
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

  // ---------------------------------------------------------------- 问题定位、导出
  function findExportIssues() {
    const out = [];
    for (const name of confirmedSheets()) withSheet(name,() => {
      for (const row of taskRows()) {
        const errors = validateRow(row);
        if (errors.length) out.push({ row, sheet:name, errors, label:`${rowLabel(row)} · ${typeOf(row)}` });
        else if (!state.completed[rowKey(row)]) out.push({ row, sheet:name, errors:[], label:`${rowLabel(row)} · ${typeOf(row)}`, turn:turnsOf(row).find((turn) => !state.turnSaved[turnKey(row,turn)]) || 1 });
      }
    });
    return out;
  }
  function locateIssue(issue) {
    if (issue.sheet && issue.sheet !== state.config.sheet) activateSheet(issue.sheet);
    const first = issue.errors[0];
    openRow(issue.row,first?.turn || issue.turn || 1);
    if (state.row !== issue.row) return;
    state.errors = issue.errors.filter((error) => error.turn === state.turn); renderEditor(); updateStatus();
    requestAnimationFrame(() => window.FramewordsIssues.flash($(`[data-field="${first?.role || 'verdict'}"]`) || $('[data-action="save-record"]')));
  }
  function showRowIssues(title, issues) {
    if (!issues.length) return;
    const unsaved = issues.filter(issue=>!issue.errors.length).length; const invalid = issues.length-unsaved;
    const manySheets = new Set(issues.map((issue) => issue.sheet)).size > 1;
    window.FramewordsIssues.show({
      title:`${title}（${issues.length} 个对话）`,
      intro:`${[invalid ? `${invalid} 个有必填项没填` : '',unsaved ? `${unsaved} 个已填写但还没保存` : ''].filter(Boolean).join('，')}。点“定位”跳到对应的对话、轮次和字段，改好后点“保存并下一条”。`,
      items:issues.map(issue=>({ title:`${manySheets ? `${issue.sheet} · ` : ''}第${issue.row}行 · ${issue.label || rowLabel(issue.row)}`, badge:issue.errors.length ? '待修改' : '未保存', detail:issue.errors.length ? issue.errors.map(error=>error.message).join('；') : '内容已填写，定位后确认并保存', locate:()=>locateIssue(issue) })),
      fixes:[{ text:'定位第一个', primary:true, run:()=>locateIssue(issues[0]) }]
    });
  }
  function needMapping(title,detail) {
    window.FramewordsIssues.show({ title, intro:detail, fixes:[{ text:'去调整映射', primary:true, run:()=>{ showView('mapping'); renderMapping(); } }] });
  }
  function locateMapping(selector) {
    if (state.view !== 'mapping') showView('mapping');
    state.mappingPreview = null; renderMapping();
    requestAnimationFrame(()=>window.FramewordsIssues.flash($(selector)));
  }
  function exportWorkbook() {
    if (Object.keys(state.workbook.parts).some((name) => name.startsWith('_xmlsignatures/'))) { toast('此工作簿带数字签名，当前原型不修改签名文件。'); return; }
    try {
      const issues = findExportIssues();
      if (issues.length) { showRowIssues('还有对话需要处理，暂时不能导出',issues); return; }
      const bytes = fflate.zipSync(buildExportParts(),{ level:1 });
      const url = URL.createObjectURL(new Blob([bytes],{ type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      const anchor = document.createElement('a'); anchor.href = url; anchor.download = state.workbook.fileName.replace(/\.xlsx$/i,'')+'_标注结果.xlsx'; anchor.click();
      setTimeout(() => URL.revokeObjectURL(url),30000);
      toast('已生成Excel并发起下载；请在浏览器下载列表确认保存。');
    } catch (error) { toast(`导出失败：${error.message}`); }
  }
  // 生成导出用的工作簿部件：写回修改、补齐下拉、写回词条、改写标签体系表。extraPatches 供质检写回状态等附加单元格。
  function buildExportParts(extraPatches = []) {
    const patches = [...Object.values(state.patches),...extraPatches];
    const parts = { ...state.workbook.parts };
    for (const path of new Set(patches.map(patch=>patch.path))) {
      let xml = fflate.strFromU8(parts[path]);
      patches.filter((patch) => patch.path === path).forEach((patch) => { xml = patchCellXml(xml,patch); });
      parseXml(xml); parts[path] = fflate.strToU8(xml);
    }
    applyDropdowns(parts);
    exportTermEdits(parts);
    tagSystem.exportSheet(parts);
    return parts;
  }

  function insertText(text) {
    const target = EDIT_ROLES.includes(state.focusedField) && state.focusedField !== 'verdict' && state.focusedField !== 'tags' ? state.focusedField : 'note';
    if (!fieldAddress(target) || cellReadOnly(fieldAddress(target))) { needMapping('当前内容没有可写入的列','问题备注还没有映射到原表的列，或者那一列只读。请在映射页给它指定一列可写的列。'); return; }
    const current = valueOf(target);
    setField(target,current+(current && !/[\s；;，,。]$/.test(current) ? '；' : '')+text); renderEditor();
    requestAnimationFrame(()=>{ const field = $(`[data-field="${target}"]`); if (field?.setSelectionRange) { field.focus(); field.setSelectionRange(field.value.length,field.value.length); } });
    toast(`已插入${LABELS[target]}，回写 ${fieldAddress(target)}`);
  }

  function exportTextFormat(format) {
    const IO = window.FramewordsIO;
    if (!IO || !state.workbook) return;
    const issues = findExportIssues();
    if (issues.length) { showRowIssues('还有对话需要处理，暂时不能导出',issues); return; }
    const base = state.workbook.fileName.replace(/\.(xlsx|jsonl|json|csv)$/i, '');
    const annotator = IO.getAnnotator();
    if (format === 'jsonl-sft') {
      const lines = [];
      for (const sheetName of confirmedSheets()) withSheet(sheetName, () => {
        for (const r of taskRows()) {
          const turns = turnsOf(r);
          if (turns.some((t) => /舍弃/.test(valueOf('verdict', r, t)))) continue;
          const messages = [];
          for (const t of turns) {
            const p = valueOf('prompt', r, t).trim();
            const ans = (valueOf('rewrite', r, t).trim() || valueOf('response', r, t).trim());
            if (p) messages.push({ role: 'user', content: p });
            if (ans) messages.push({ role: 'assistant', content: ans });
          }
          if (messages.length >= 2) lines.push(JSON.stringify({ id: rowLabel(r), messages, annotator: annotator || valueOf('annotator', r) || undefined }));
        }
      });
      if (!lines.length) { toast('没有可导出的有效对话（已自动过滤舍弃项）。'); return; }
      IO.downloadBlob(new Blob([lines.join('\n') + '\n'], { type: 'application/x-ndjson;charset=utf-8' }), `${base}_sft_messages.jsonl`);
      toast(`已导出 ${lines.length} 条 SFT 微调多轮语料 (.jsonl)。`);
      return;
    }
    if (format === 'jsonl-dpo') {
      const pairs = [];
      for (const sheetName of confirmedSheets()) withSheet(sheetName, () => {
        for (const r of taskRows()) {
          const history = [];
          for (const t of turnsOf(r)) {
            const p = valueOf('prompt', r, t).trim();
            const orig = valueOf('response', r, t).trim();
            const rew = valueOf('rewrite', r, t).trim();
            if (rew && rew !== orig) {
              pairs.push(JSON.stringify({
                id: `${rowLabel(r)}_T${t}`,
                context: history.length ? [...history] : undefined,
                prompt: p,
                chosen: rew,
                rejected: orig,
                problem_tags: splitTags(valueOf('tags', r, t)),
                note: valueOf('note', r, t) || undefined,
                annotator: annotator || valueOf('annotator', r) || undefined,
              }));
            }
            if (p) history.push({ role: 'user', content: p });
            history.push({ role: 'assistant', content: rew || orig });
          }
        }
      });
      if (!pairs.length) { toast('当前还没有已填写“改写回答”的轮次，无法生成 DPO 偏好对比集。'); return; }
      IO.downloadBlob(new Blob([pairs.join('\n') + '\n'], { type: 'application/x-ndjson;charset=utf-8' }), `${base}_dpo_rewrite.jsonl`);
      toast(`已导出 ${pairs.length} 组改写偏好对 (dpo.jsonl)。`);
      return;
    }
    if (format === 'csv') {
      const cols = headerColumns();
      const csvRows = [cols.map((c) => c.label || c.column)];
      for (const r of taskRows()) csvRows.push(cols.map((c) => cellValue(dataSheet(), `${c.column}${r}`)));
      IO.downloadBlob(new Blob([IO.toCsvString(csvRows)], { type: 'text/csv;charset=utf-8' }), `${base}_审核结果.csv`);
      toast('已导出 UTF-8 CSV 审核明细。');
    }
  }

  // ---------------------------------------------------------------- 事件
  function routeAction(action) {
    const actions = {
      import:() => {
        if (QC_MODE || !window.FramewordsIO) { showView('import'); renderImport(); return; }
        window.FramewordsIO.openImportModal('text', {
          currentFileName: state.workbook?.fileName || '',
          onPickFile: (file) => file ? importTaskFile(file) : $('#excel-file').click(),
          onOpenMapping: () => { if (state.workbook) { showView('mapping'); renderMapping(); } },
          onLoadDemo: () => loadDemo({ silent: true, restoreWork: true }),
        });
      },
      'choose-file':() => $('#excel-file').click(),
      demo:() => loadDemo({ silent: true, restoreWork: true }),
      list:showList,
      work:() => {
        if (!state.workbook) return;
        if (!state.config.confirmed) { confirmMapping(true); return; }
        if (state.row && taskRows().includes(state.row)) showView('work');
        else routeAction('resume');
      },
      resume:() => {
        const rows = navRows();
        const next = pendingQueue.first(rows);
        if (next !== undefined) openRow(next);
        else toast('全部对话都已标注，可以导出预览。');
      },
      'resume-last':() => {
        const data = readResume();
        if (!data) { toast('还没有可恢复的位置。'); return; }
        if (data.sheet && data.sheet !== state.config.sheet) activateSheet(data.sheet);
        openRow(Number(data.row), Number(data.turn) || 1);
      },
      mapping:() => { showView('mapping'); renderMapping(); }, 'confirm-mapping':confirmMapping, 'confirm-start':() => confirmMapping(true),
      'auto-map':() => { autoMapFields(); renderMapping(); toast('已按表头重新识别字段。'); },
      preview:() => { if (!state.workbook) return; if (!state.config.confirmed) { showList(); return; } if (qc) qc.showReport(); else { showView('preview'); renderPreview(); } }, download:exportWorkbook,
      save:() => { if (saveDraft()) toast('本机草稿已保存。'); }, complete:completeGroup, 'save-record':completeRow, 'save-turn':saveTurnOnly, 'clear-turn':clearTurn, inherit:inheritPrevious, 'toggle-flag':toggleRowFlag,
      next:() => { if (!saveDraft()) return; const rows = navRows(); const next = rows[rows.indexOf(state.row)+1]; if (next !== undefined) openRow(next,1); else openExport('已经是最后一个对话，已进入回写预览 / 导出。'); },
      'prev-row':() => stepRow(-1), 'next-row':() => stepRow(1), 'prev-turn':() => openTurn(state.turn-1), 'next-turn':() => openTurn(state.turn+1),
      validate:() => { state.errors = validateRow(); updateStatus(); renderEditor(); showDrawer('validation'); },
      rules:() => showDrawer('rules'), index:() => showDrawer('index'), source:() => showDrawer('source'), shortcuts:() => showDrawer('shortcuts'), 'close-drawer':() => { $('#drawer').hidden = true; },
      tags:openTagControls, 'close-tags':() => ($('#tag-system-menu').hidden = true), 'new-custom-tag':() => tagSystem.openAdd([]), 'close-custom-tag':() => $('#custom-tag-dialog').close(),
      terms:openTermMenu, 'close-terms':() => $('#term-menu')?.hidePopover(),
      'add-tool':() => openTermEditor(true), 'new-term':() => openTermEditor(true), 'edit-term':() => openTermEditor(false), 'close-term':() => $('#term-dialog').close(),
      collapse:() => { state.collapsed = !state.collapsed; renderWorkHeader(); saveLayout(); }, 'toggle-details':() => { state.detailsHidden = !state.detailsHidden; renderWorkHeader(); saveLayout(); },
      'toggle-diff':() => { state.showDiff = !state.showDiff; renderConversation(); saveLayout(); }, quote:quoteSelection,
      'font-smaller':() => { state.fontSize = Math.max(12,state.fontSize-1); renderConversation(); saveLayout(); }, 'font-larger':() => { state.fontSize = Math.min(20,state.fontSize+1); renderConversation(); saveLayout(); },
      'rewrite-from-response':() => fillRewrite('response'), 'rewrite-from-reference':() => fillRewrite('reference')
    };
    actions[action]?.();
  }
  function fillRewrite(role) {
    if (valueOf('rewrite').trim() && !confirm('改写框里已有内容，用它覆盖吗？')) return;
    setField('rewrite',valueOf(role)); renderConversation(); renderEditor();
    requestAnimationFrame(() => $('[data-field="rewrite"]')?.focus());
  }
  async function loadDemo(opts = {}) {
    const sample = opts.publishedResults ? window.JianjiCompletedCases.text : window.TEXT_SAMPLE;
    if (!sample) { toast('示例数据未加载，请确认 prototype/text_sample.js 存在。'); return; }
    await loadWorkbook(Uint8Array.from(atob(sample.data),(char) => char.charCodeAt(0)),sample.fileName,'',{ ...opts, isSample:true });
  }
  function saveLayout() {
    try { localStorage.setItem(PREF_KEY,JSON.stringify({ width:state.localWidth, collapsed:state.collapsed, detailsHidden:!!state.detailsHidden, fontSize:state.fontSize, showDiff:state.showDiff })); } catch { /* 布局偏好存不下不影响使用 */ }
  }

  function setupEvents() {
    $('#quote-near-selection').addEventListener('pointerdown', event => event.preventDefault());
    document.addEventListener('selectionchange', positionQuoteButton);
    document.addEventListener('scroll', positionQuoteButton, {capture:true, passive:true});
    window.addEventListener('resize', positionQuoteButton);
    $('#term-form').addEventListener('submit',event=>{ event.preventDefault(); saveTermEditor(); });
    $('#local-term-form')?.addEventListener('submit',event=>{
      event.preventDefault();
      const input = $('#local-term-input');
      addLocalTerm(input?.value);
      if (input) input.value = '';
    });
    $('#toast').addEventListener('mouseenter',()=>clearTimeout(state.toastTimer));
    $('#toast').addEventListener('mouseleave',()=>{ clearTimeout(state.toastTimer); state.toastTimer = setTimeout(()=>{ $('#toast').hidden = true; },Number($('#toast').dataset.duration) || 5000); });
    const split = $('#wb-split');
    const resize = width => {
      state.localWidth = Math.max(300, Math.min(innerWidth * 0.58, 680, width));
      $('#wb-body').style.setProperty('--inspector-width',`${state.localWidth}px`);
    };
    split.addEventListener('pointerdown', event => {
      const start = event.clientX, width = $('#inspector').offsetWidth;
      const sign = document.body.dataset.inspector === 'left' ? 1 : -1;
      split.setPointerCapture(event.pointerId);
      const move = e => resize(width + sign * (e.clientX-start));
      split.addEventListener('pointermove',move);
      split.addEventListener('lostpointercapture', () => { split.removeEventListener('pointermove',move); saveLayout(); },{once:true});
    });
    split.addEventListener('keydown',event => {
      if (!['ArrowLeft','ArrowRight'].includes(event.key)) return;
      event.preventDefault();
      resize($('#inspector').offsetWidth + ((event.key === 'ArrowLeft') === (document.body.dataset.inspector !== 'left') ? 16 : -16));
      saveLayout();
    });
    document.addEventListener('click',(event) => {
      const turnNode = event.target.closest('#chat-view .chat-turn');
      if (turnNode && !String(window.getSelection()).trim() && Number(turnNode.dataset.turn) !== state.turn && !event.target.closest('summary')) { openTurn(turnNode.dataset.turn); return; }
      const target = event.target.closest('button,[data-row]');
      if (!target) return;
      if (target.dataset.ioExport) { exportTextFormat(target.dataset.ioExport); return; }
      if (target.hasAttribute('data-preview-sheet')) selectMappingPreview(target.dataset.previewSheet);
      if (target.dataset.previewSource) selectMappingPreview(state.config[target.dataset.previewSource],true);
      if (target.dataset.switchSheet) switchSheet(target.dataset.switchSheet);
      if (target.dataset.sheetTermEdit) { openTermEditor(false, Number(target.dataset.sheetTermEdit)); return; }
      if (target.dataset.action) {
        if (target.closest('#record-menu')) $('#record-menu')?.hidePopover();
        routeAction(target.dataset.action);
      }
      if (target.dataset.row) openRow(Number(target.dataset.row));
      if (target.dataset.turn && target.closest('.turn-pills')) openTurn(target.dataset.turn);
      if (target.dataset.verdict !== undefined) { setField('verdict',target.dataset.verdict === valueOf('verdict') ? '' : target.dataset.verdict); state.errors = state.errors.filter((issue) => issue.role !== 'verdict'); renderConversation(); renderEditor(); }
      if (target.dataset.untag !== undefined) { setField('tags',splitTags(valueOf('tags')).filter((tag) => tag !== target.dataset.untag).join(tagSeparator())); renderConversation(); renderEditor(); }
      if (target.dataset.filter) { state.filter = target.dataset.filter; state.listIndex = 0; renderList(); }
      if (target.dataset.typeFilter) { state.typeFilter = target.dataset.typeFilter; state.listIndex = 0; renderList(); }
      if (target.dataset.queueMode) { state.queueMode = target.dataset.queueMode; renderList(); }
      if (target.dataset.term) useTerm(target.dataset.term);
      if (target.dataset.termUse) useTerm(target.dataset.termUse);
      if (target.dataset.termDel) removeLocalTerm(target.dataset.termDel);
      if (target.dataset.insert !== undefined) insertText(target.dataset.insert);
      if (target.dataset.errorRole) { $('#drawer').hidden = true; if (Number(target.dataset.errorTurn) !== state.turn) { const keep = state.errors; openTurn(target.dataset.errorTurn); state.errors = keep; renderEditor(); updateStatus(); } requestAnimationFrame(() => window.FramewordsIssues.flash($(`[data-field="${target.dataset.errorRole}"]`))); }
    });
    document.addEventListener('focusin',(event) => {
      if (!event.target.matches('#editor-content textarea[data-field], #editor-content input[data-field]')) return;
      state.focusedField = event.target.dataset.field;
      window.FramewordsIO.placeTermRail(event.target);
    });
    document.addEventListener('input',(event) => {
      const target = event.target;
      if (target.dataset?.field && target.matches('textarea,input')) {
        setField(target.dataset.field,target.value);
        target.classList.remove('invalid');
        if (target.dataset.field === 'rewrite') {
          const meta = $('#rewrite-char-meta');
          if (meta) meta.textContent = lineLengthMeta(target.value);
          clearTimeout(state.diffTimer);
          state.diffTimer = setTimeout(renderConversation,400);
        }
      }
      if (target.id === 'index-search') { const position = target.selectionStart; showDrawer('index',target.value); const input = $('#index-search'); input.focus(); input.setSelectionRange(position,position); }
    });
    document.addEventListener('change',(event) => {
      const target = event.target;
      if (target.id === 'auto-skip-preflight') { try { localStorage.setItem('jianji-auto-skip-preflight', target.checked ? '1' : '0'); } catch {} return; }
      if (target.id === 'sheet-select') { activateSheet(target.value); state.mappingPreview = null; renderMapping(); }
      if (target.id === 'header-row') { state.config.header = Math.max(1,Number(target.value) || 1); autoMapFields(); renderMapping(); }
      if (target.dataset.columnMap) { const previous = mappingOf(target.dataset.columnMap); setMapping(target.dataset.columnMap,target.value,previous && TURN_ROLES.includes(target.value) ? previous.turn : guessTurn(target.dataset.columnMap)); renderMapping(); }
      if (target.dataset.columnTurn) { const mapping = mappingOf(target.dataset.columnTurn); if (mapping) { setMapping(target.dataset.columnTurn,mapping.role,Number(target.value)); renderMapping(); } }
      if (target.dataset.sheetRole) { state.config[target.dataset.sheetRole] = target.value; renderMapping(); }
      if (target.id === 'annotation-select') openRow(Number(target.value),1);
    });
    $('#excel-file').addEventListener('change',async (event) => { const file = event.target.files[0]; if (file) await importTaskFile(file); event.target.value = ''; });
    document.addEventListener('dragover',(event) => { if (state.view === 'import') { event.preventDefault(); $('#drop-zone')?.classList.add('drag-over'); } });
    document.addEventListener('dragleave',(event) => { if (state.view === 'import' && !event.relatedTarget) $('#drop-zone')?.classList.remove('drag-over'); });
    document.addEventListener('drop',async (event) => {
      if (state.view !== 'import') return;
      event.preventDefault();
      $('#drop-zone')?.classList.remove('drag-over');
      const file = event.dataTransfer?.files?.[0];
      if (file) await importTaskFile(file);
    });
    document.addEventListener('keydown',(event) => {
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
      if (state.view !== 'work' || event.isComposing || document.querySelector('dialog[open], .popup:popover-open')) return;
      const typing = /^(INPUT|TEXTAREA|SELECT)$/.test(event.target.tagName);
      const key = event.key.toLowerCase();
      if ((event.ctrlKey || event.metaKey) && key === 'enter' && $('#drawer').hidden) { event.preventDefault(); if (!event.repeat) completeRow(); return; }
      if ((event.ctrlKey || event.metaKey) && key === 's' && $('#drawer').hidden) { event.preventDefault(); if (!event.repeat) (qc ? qc.saveOnly : saveTurnOnly)(); return; }
      if ((event.ctrlKey || event.metaKey) && (key === 'z' || key === 'y')) {
        event.preventDefault();
        if (!event.repeat) (key === 'y' || event.shiftKey ? redoStep : undoStep)();
        return;
      }
      if (event.altKey && !event.ctrlKey && !event.metaKey && key === 'f' && !event.repeat) { event.preventDefault(); toggleRowFlag(); return; }
      if (event.altKey && ['ArrowLeft','ArrowRight'].includes(event.key)) { event.preventDefault(); openTurn(state.turn+(event.key === 'ArrowLeft' ? -1 : 1)); return; }
      if (event.altKey && ['ArrowUp','ArrowDown'].includes(event.key)) { event.preventDefault(); stepRow(event.key === 'ArrowUp' ? -1 : 1); return; }
      if (typing && !$('#drawer').hidden) return;
      if (!typing && !event.ctrlKey && !event.altKey && !event.metaKey && key === 'r' && !event.repeat) { event.preventDefault(); if (!$('#drawer').hidden && state.drawer === 'rules') $('#drawer').hidden = true; else showDrawer('rules'); return; }
      if (typing || event.ctrlKey || event.altKey || event.metaKey || !$('#drawer').hidden) return;
      if (/^[1-9]$/.test(event.key)) { const option = [...document.querySelectorAll('.verdict-option')][Number(event.key)-1]; if (option && !option.disabled) { event.preventDefault(); option.click(); return; } }
      if (key === 'q') { event.preventDefault(); quoteSelection(); return; }
      if (key === '[') { event.preventDefault(); if (turnCount(state.row) > 1 && state.turn > 1) openTurn(state.turn - 1); else stepRow(-1); return; }
      if (key === ']') { event.preventDefault(); if (turnCount(state.row) > 1 && state.turn < turnCount(state.row)) openTurn(state.turn + 1); else stepRow(1); return; }
      if (event.key === '?') { event.preventDefault(); showDrawer('shortcuts'); }
    });
  }
  // 手动把一列改成每轮的字段时，默认归到左边最近一列所在的轮。
  function guessTurn(column) {
    const columns = headerColumns().map((item) => item.column); let turn = 1;
    for (const item of columns) { if (item === column) break; const mapping = mappingOf(item); if (mapping && TURN_ROLES.includes(mapping.role)) turn = mapping.turn; }
    return turn;
  }

  // ---------------------------------------------------------------- 质检列（质检结果 / 质检意见 / 质检员）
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
  function writeQcCells(row,values) { for (const role of QC_ROLES) if (values[role] !== undefined && state.config.fields[role]) writeCell(role,row,1,values[role]); }
  const qcCells = (row) => Object.fromEntries(QC_ROLES.map(role=>[role,valueOf(role,row,1)]));
  const qcColumns = () => QC_ROLES.filter(role=>state.config.fields[role]).map(role=>({ role, column:state.config.fields[role], label:LABELS[role] }));

  // ---------------------------------------------------------------- 质检接入（仅 ?mode=qc 时启用）
  const qcRowPatches = (row) => Object.values(state.patches).filter(patch=>patch.path === dataSheet().path && Number(patch.address.match(/\d+$/)[0]) === Number(row) && patch.role !== 'status' && !QC_ROLES.includes(patch.role));
  qc = window.FramewordsQC?.init({
    kind:'text', groupNoun:'对话', typeNames:TYPE_NAMES, toast,
    hash:() => state.workbook.hash, sheetName:() => state.config.sheet, fileName:() => state.workbook.fileName,
    taskRows, typeOf, validate:(row) => validateRow(row),
    isAnnotated:(row) => !!state.completed[rowKey(row)] || valueOf('status',row) === '已标注',
    groupLabel:(row) => `${rowLabel(row)} · ${valueOf('prompt',row,1).slice(0,24)}`,
    rowSignature:(row) => JSON.stringify(qcRowPatches(row).map(patch=>[patch.address,patch.value])),
    addQcColumns, writeQcCells, qcColumns,
    rowChanges:(row) => qcRowPatches(row).filter(patch=>!live || live.editedByQc(patchKey(dataSheet(),patch.address))).map(patch=>({role:patch.role,label:patch.label || LABELS[patch.role] || patch.address,address:patch.address,original:patch.original,value:patch.value})),
    revertRow:(row) => { for (const patch of qcRowPatches(row)) delete state.patches[patchKey(dataSheet(),patch.address)]; saveDraft(); },
    statusPatch:(row,value) => { const address = fieldAddress('status',row,1); return address && !cellReadOnly(address) ? {path:dataSheet().path,address,value,type:'inlineStr'} : null; },
    openRow, currentRow:() => state.row, showView, saveDraft, buildExportParts,
    loadWorkbook:(bytes,fileName,base) => loadWorkbook(bytes,fileName,base), confirmMapping, hasWorkbook:() => !!state.workbook,
    refreshHeader:renderWorkHeader,
    rerender:() => { renderWorkHeader(); renderConversation(); renderEditor(); updateStatus(); }
  }) || null;

  const isPublishedResultsRoute = () => !QC_MODE &&
    new URLSearchParams(location.search).get('sample') === 'completed';

  async function openReviewRoute() {
    if (isPublishedResultsRoute() && location.hash === '#tasks') {
      await loadDemo({ silent:true, restoreWork:true, publishedResults:true });
      return;
    }
    const hash = location.hash.slice(1);
    const isDemo = new URLSearchParams(location.search).get('demo') === '1';
    if (!isDemo && !['demo','tasks','work','preview'].includes(hash)) return;
    await loadDemo();
    if (!state.workbook || QC_MODE) return;
    if (hash === 'demo') return;
    if (hash === 'work') { confirmMapping(true); return; }
    confirmMapping(false);
    if (hash === 'preview') { showView('preview'); renderPreview(); }
  }

  try { const preferences = JSON.parse(localStorage.getItem(PREF_KEY) || 'null'); if (preferences) { state.localWidth = Math.max(360,Math.min(680,preferences.width || 375)); state.collapsed = !!preferences.collapsed; state.detailsHidden = !!preferences.detailsHidden; state.fontSize = preferences.fontSize || 14; state.showDiff = preferences.showDiff !== false; } } catch { /* 使用默认布局 */ }
  setupEvents();
  if (QC_MODE) { showView('import'); renderImport(); }
  openReviewRoute();
  if (new URLSearchParams(location.search).get('handoff') === '1') {
    window.FramewordsHandoff?.consumePendingWorkbook().then((item) => {
      if (item?.bytes) {
        history.replaceState(null, '', location.pathname);
        loadWorkbook(new Uint8Array(item.bytes), item.fileName);
      }
    });
  } else if (!QC_MODE && !location.hash && new URLSearchParams(location.search).get('demo') !== '1') {
    (async () => {
      const resume = new URLSearchParams(location.search).get('resume');
      const saved = await window.FramewordsIO?.loadActiveWorkbook('text', resume);
      if (state.workbook) return;
      if (resume && !saved?.bytes) {
        showView('import'); renderImport();
        toast('原工作簿不在本机缓存中，请选择原文件恢复草稿。');
        return;
      }
      if (saved?.bytes) {
        await loadWorkbook(new Uint8Array(saved.bytes), saved.fileName, '', { silent: true, restoreWork: true, expectedHash:resume });
      } else {
        await loadDemo({ silent:true, restoreWork:true, publishedResults:true });
      }
    })();
  }

  // ---------------------------------------------------------------- 实时同步接入（标注端共享进度；质检端 ?mode=qc&live=会话 实时质检）
  live = window.FramewordsLive?.attach({
    kind:'text', isQc:QC_MODE, state, groupDoneKey:'groupCompleted', groupNoun:'对话', toast, labels:LABELS, qcRoles:QC_ROLES, qcCells,
    view:() => state.view, hasWorkbook:() => !!state.workbook, currentRow:() => state.row, taskRows,
    rowLabel:(row) => rowLabel(row),
    progress:() => ({ done:taskRows().filter(row=>state.completed[rowKey(row)]).length, total:taskRows().length }),
    openRow, showList, saveDraft, confirmMapping, loadWorkbook:(bytes,fileName,base) => loadWorkbook(bytes,fileName,base),
    refreshHeader:() => { if (state.view === 'work' && state.row) { renderWorkHeader(); renderConversation(); } },
    refresh:() => {
      if (state.view === 'work' && state.row) { state.turn = Math.min(state.turn,turnCount(state.row)); renderWorkHeader(); renderConversation(); renderEditor(); updateStatus(); }
      else if (state.view === 'list') showList();
      else if (state.view === 'mapping') renderMapping();
    }
  }) || null;
})();
