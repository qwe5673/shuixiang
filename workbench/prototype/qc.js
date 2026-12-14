(() => {
  'use strict';
  // 剪迹质检模块：视频与文生图工作台共用。工作台以 ?mode=qc 打开时启用，
  // 提供抽检设置、抽检任务列表、编辑区质检判定面板、质检报告与质检结果导出。
  // 两种质检方式：导入标注结果抽检；或 ?mode=qc&live=会话 实时质检（与标注员同时打开同一份数据，见 live.js）。
  const SESSION_KEY = 'framewords-qc-session';
  const VERDICTS = { pass:{label:'通过',icon:'✓'}, fixed:{label:'修改后通过',icon:'✎'}, reject:{label:'驳回',icon:'✕'} };
  const ISSUE_TYPES = {
    video:['描述不准确或有遗漏','时间段不准确','答案错误','可回答性判断错误','事件名称或分类错误','标签错误或遗漏','信息来源选择错误','不符合标注规则','错别字或格式问题'],
    text:['审核结果判断错误','错误类型遗漏或错选','问题备注不清楚','改写仍有错误','改写未保留原意或格式','舍弃理由不充分','优质源缺失或不可靠','不符合标注规则','错别字或格式问题'],
    t2i:['评分偏差','缺失或错误元素遗漏','缺陷未框选或框选不准','缺陷说明不准确','反推提示词不准确','排序不合理','标签错误或遗漏','不符合标注规则','错别字或格式问题']
  };
  const DEFAULT_SETTINGS = { mode:'ratio', ratio:20, count:20, stratify:true, onlyDone:true, seed:0, writeRejectStatus:true };
  const config = () => window.FRAMEWORDS_QC_CONFIG || {};
  const KIND_NAMES = { video:'视频标注', t2i:'文生图标注', text:'文本标注' };
  const isQcMode = () => new URLSearchParams(location.search).get('mode') === 'qc';
  const esc = (value) => String(value ?? '').replace(/[&<>"']/g, (char) => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[char]));
  const pct = (part,whole) => whole ? `${Math.round(part/whole*1000)/10}%` : '—';
  const now = () => new Date().toLocaleString('zh-CN',{hour12:false});

  // ---------------------------------------------------------------- 登录壳
  function readSession() {
    try {
      const session = JSON.parse(sessionStorage.getItem(SESSION_KEY) || 'null');
      if (!session?.name) return null;
      if (Date.now()-session.at > (config().sessionHours || 8)*3600000) { sessionStorage.removeItem(SESSION_KEY); return null; }
      return session;
    } catch { return null; }
  }
  async function sha256(text) {
    if (!crypto.subtle) return window.sha256(text);
    const bytes = await crypto.subtle.digest('SHA-256',new TextEncoder().encode(text));
    return [...new Uint8Array(bytes)].map(value=>value.toString(16).padStart(2,'0')).join('');
  }
  const passwordEnabled = () => !!String(config().passwordSha256 || '').trim();
  async function verifyPassword(input) {
    if (!passwordEnabled()) return true;
    return (await sha256(String(input))) === String(config().passwordSha256).trim().toLowerCase();
  }
  const login = (name) => sessionStorage.setItem(SESSION_KEY,JSON.stringify({name:String(name).trim(),at:Date.now()}));
  const logout = () => sessionStorage.removeItem(SESSION_KEY);

  // ---------------------------------------------------------------- 抽样
  function mulberry32(seed) {
    return () => { seed |= 0; seed = seed + 0x6D2B79F5 | 0; let t = Math.imul(seed ^ seed >>> 15, 1 | seed); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296; };
  }
  // 按任务类型分组后计算每组抽取条数：比例向上取整且每类至少1条；固定条数按最大余数法分配。
  function planSample(rows, typeOf, typeNames, settings) {
    const byType = new Map();
    for (const name of typeNames) byType.set(name,[]);
    for (const row of rows) { const type = typeOf(row); if (!byType.has(type)) byType.set(type,[]); byType.get(type).push(row); }
    const types = [...byType.entries()].filter(([,list])=>list.length);
    const total = rows.length; const plan = new Map(types.map(([type,list])=>[type,{total:list.length,take:0}]));
    if (settings.mode === 'all') types.forEach(([type,list])=>plan.get(type).take = list.length);
    else if (!settings.stratify) {
      const n = settings.mode === 'ratio' ? Math.ceil(total*settings.ratio/100) : Math.min(total,settings.count);
      return {plan:null,n:Math.min(total,Math.max(total ? 1 : 0,n)),byType};
    } else if (settings.mode === 'ratio') types.forEach(([type,list])=>plan.get(type).take = Math.min(list.length,Math.max(1,Math.ceil(list.length*settings.ratio/100))));
    else {
      const n = Math.min(total,settings.count);
      const shares = types.map(([type,list])=>({type,exact:n*list.length/total,size:list.length}));
      shares.forEach(share=>{ share.take = Math.min(share.size,Math.floor(share.exact)); });
      if (n >= types.length) shares.forEach(share=>{ if (!share.take) share.take = 1; });
      let left = n-shares.reduce((sum,share)=>sum+share.take,0);
      for (const share of [...shares].sort((a,b)=>(b.exact-Math.floor(b.exact))-(a.exact-Math.floor(a.exact)))) { if (left <= 0) break; if (share.take < share.size) { share.take++; left--; } }
      shares.forEach(share=>plan.get(share.type).take = share.take);
    }
    return {plan,byType};
  }
  function drawSample(rows, typeOf, typeNames, settings) {
    const random = mulberry32(settings.seed);
    const shuffle = (list) => { const copy = [...list]; for (let i = copy.length-1; i > 0; i--) { const j = Math.floor(random()*(i+1)); [copy[i],copy[j]] = [copy[j],copy[i]]; } return copy; };
    const {plan,n,byType} = planSample(rows,typeOf,typeNames,settings);
    const picked = plan ? [...plan.entries()].flatMap(([type,item])=>shuffle(byType.get(type)).slice(0,item.take)) : shuffle(rows).slice(0,n);
    return picked.sort((a,b)=>a-b);
  }

  // 写工作表、追加工作表使用共用的 Excel 工具（prototype/xlsx_tools.js）。
  const sheetXml = (rows, widths) => window.FramewordsXlsx.sheetXml(rows, widths);
  const addSheets = (parts, sheets) => window.FramewordsXlsx.addSheets(parts, sheets);

  // ---------------------------------------------------------------- 工作台接入
  function init(app) {
    if (!isQcMode()) return null;
    const session = readSession();
    if (!session) { location.replace(`质检.html?next=${encodeURIComponent(decodeURIComponent(location.pathname.split('/').pop())+location.search)}`); return null; }
    const $ = (selector) => document.querySelector(selector);
    const issueTypes = ISSUE_TYPES[app.kind] || ISSUE_TYPES.video;
    let batch = null; let filter = '全部';
    const LIVE = new URLSearchParams(location.search).get('live'); // 实时质检的会话编号
    const STORE_KEY = LIVE ? `jianji-live-review-${LIVE}` : `framewords-qc-${app.kind}`;
    const liveLink = () => window.FramewordsLive?.current || null;

    if ($('#build-tag')) {
    // 适配剪迹顶栏与工作台头部
    document.body.classList.add('qc-mode');
    if (LIVE) document.body.classList.add('live-qc');
    if ($('#list-nav')) $('#list-nav').textContent = LIVE ? '质检任务' : '抽检任务';
    if ($('#export-nav')) $('#export-nav').textContent = '质检报告';
    if ($('#build-tag')) $('#build-tag').textContent = `质检员 · ${session.name}`;
    if ($('#back-list-btn')) $('#back-list-btn').textContent = '← 抽检清单';
    if ($('#wb-preview-btn')) $('#wb-preview-btn').textContent = '质检报告';
    const appSwitcherBtn = $('.app-switcher-btn');
    if (appSwitcherBtn) appSwitcherBtn.textContent = `${KIND_NAMES[app.kind]}质检`;

    const switcher = $('#switch-workbench');
    if (switcher) {
      const url = switcher.getAttribute('href') || '';
      if (!url.includes('mode=qc')) switcher.setAttribute('href', `${url}?mode=qc`);
    }
    const logoutBtn = document.createElement('button');
    logoutBtn.type = 'button';
    logoutBtn.className = 'tiny ghost';
    logoutBtn.dataset.qcAction = 'logout';
    logoutBtn.textContent = '退出质检';
    $('#build-tag')?.after(logoutBtn);

    } else {
    // 顶栏、状态栏切换为质检模式
    document.body.classList.add('qc-mode');
    if (LIVE) document.body.classList.add('live-qc');
    $('.prototype-badge').textContent = LIVE ? '实时质检 · v2.1' : '质检模式 · v2.1';
    $('#list-nav').textContent = LIVE ? '质检任务' : '抽检任务'; $('#export-nav').textContent = '质检报告 / 导出';
    const avatar = $('.topbar .avatar'); if (avatar) { avatar.textContent = session.name.slice(0,1); avatar.nextElementSibling.textContent = `质检员 · ${session.name}`; }
    const exit = document.createElement('a'); exit.className = 'qc-exit'; exit.href = '质检.html'; exit.textContent = '退出质检'; exit.dataset.qcAction = 'logout';
    $('.topbar').append(exit);
    // 顶栏的工作台切换在质检模式下切到对应工作台的质检
    document.querySelectorAll('.header-switch a').forEach((link) => { if (!link.getAttribute('aria-current')) link.href += '?mode=qc'; });
    const progressBadge = document.createElement('span'); progressBadge.id = 'qc-progress'; progressBadge.className = 'qc-progress';
    $('#work-view .statusbar [data-action="validate"]')?.after(progressBadge);
    const nextButton = $('#work-view .statusbar [data-action="next"]'); if (nextButton) nextButton.textContent = `下一${app.groupNoun} →`;

    }
    const load = () => { try { return JSON.parse(localStorage.getItem(STORE_KEY) || 'null'); } catch { return null; } };
    const save = () => { try { localStorage.setItem(STORE_KEY,JSON.stringify(batch)); return true; } catch (error) { app.toast(`质检进度保存失败：${error.message}`); return false; } };
    // 实时质检：范围是标注员表里的全部条目，随对方新增、删除而变化。
    const syncSample = () => { if (batch?.live) batch.sample = [...app.taskRows()].sort((a,b)=>a-b); };
    const isSampled = (row) => batch?.live ? app.taskRows().includes(Number(row)) : !!batch?.sample.includes(Number(row));
    const record = (row) => batch?.records[row] || null;
    const signature = (row) => batch?.live && app.rowSignature ? app.rowSignature(row) : JSON.stringify(app.rowChanges(row).map(change=>[change.role,change.value]));
    const decided = (row) => { const item = record(row); return !!item?.decided && item.signature === signature(row); };
    const verdictOf = (row) => decided(row) ? record(row).verdict : null;
    const candidates = (settings) => app.taskRows().filter(row=>!settings.onlyDone || app.isAnnotated(row));
    const counts = (rows) => {
      const result = {total:rows.length,decided:0,pass:0,fixed:0,reject:0};
      for (const row of rows) { const verdict = verdictOf(row); if (verdict) { result.decided++; result[verdict]++; } }
      result.pending = result.total-result.decided; result.qualified = result.pass+result.fixed;
      return result;
    };
    const typeName = (row) => app.typeOf(row);
    const groupTitle = (row) => app.groupLabel(row);

    function updateProgress() {
      if ($('#wb-progress-text')) {
      const text = $('#wb-progress-text');
      const bar = $('#wb-progress-bar');
      if (!batch) {
        if (text) text.textContent = '';
        if (bar) bar.style.width = '0%';
        return;
      }
      const c = counts(batch.sample);
      publish(c);
      if (text) text.textContent = `已检 ${c.decided}/${c.total} · 合格 ${pct(c.qualified, c.decided)}`;
      if (bar) bar.style.width = `${c.total ? Math.round(c.decided / c.total * 100) : 0}%`;
    
        return;
      }
      if (!batch) { document.getElementById('qc-progress').textContent = ''; return; }
      syncSample();
      const c = counts(batch.sample);
      document.getElementById('qc-progress').textContent = `已质检 ${c.decided}/${c.total} · 合格率 ${pct(c.qualified,c.decided)}`;
      publish(c);
    }
    // 实时质检：把有效的判定同步给标注员（判定后内容又被改动的不算）。
    let published = '';
    function publish(c = counts(batch.sample)) {
      const link = liveLink();
      if (!batch?.live || !link) return;
      const records = Object.fromEntries(batch.sample.filter(verdictOf).map(row=>{ const item = record(row); return [row,{verdict:item.verdict,issues:item.issues || [],comment:item.comment || '',changed:item.changed || [],reviewer:item.reviewer,at:item.at}]; }));
      const progress = {decided:c.decided,total:c.total,pass:c.pass,fixed:c.fixed,reject:c.reject};
      const text = JSON.stringify([records,progress]);
      if (text === published) return;
      published = text; link.publishRecords(records,progress);
    }
    // 质检列：在数据表末尾新增“质检结果 / 质检意见 / 质检员”三列，判定时写入；实时质检时标注端自动得到同样的映射。
    const columnsNote = () => { const columns = app.qcColumns?.() || []; return columns.length ? `质检列：${columns.map(item=>`${item.label}(${item.column})`).join('、')}` : ''; };
    const columnsButton = () => !app.addQcColumns ? '' : (app.qcColumns().length >= 3 ? `<span class="qc-columns-note" title="判定会写入这些列，导出时保留">${esc(columnsNote())}</span>` : '<button data-qc-action="add-columns" title="在数据表末尾新增 质检结果 / 质检意见 / 质检员 三列，判定时自动写入">＋ 增加质检列</button>');
    function addColumns() {
      const added = app.addQcColumns?.() || [];
      if (!added.length) return;
      // 已经判定过的条目补写到新列
      for (const row of batch?.sample || []) if (verdictOf(row)) writeColumns(row,record(row));
      app.saveDraft();
      if (app.currentRow() && $('#work-view') && !$('#work-view').hidden) app.rerender(); else showList();
      app.toast(`已在数据表末尾新增质检列：${added.map(item=>`${item.label}（${item.column}列）`).join('、')}。判定会写入这些列${batch?.live ? '，标注员的工作台已同步映射' : ''}。`,{duration:7000});
    }
    function writeColumns(row,item) {
      if (!app.writeQcCells || !app.qcColumns().length) return;
      app.writeQcCells(row,{qcResult:VERDICTS[item.verdict].label,qcNote:[(item.issues || []).join('、'),item.comment || ''].filter(Boolean).join('：'),qcBy:`${item.reviewer || session.name} ${item.at || ''}`.trim()});
    }

    // -------- 导入页说明
    function decorateImport() {
      if ($('.import-intro')) {
      const intro = $('#import-view .import-intro');
      if (intro) {
        const h1 = intro.querySelector('h1');
        const p = intro.querySelector('p');
        const btn = intro.querySelector('.primary');
        if (h1) h1.textContent = KIND_NAMES[app.kind] + '质检';
        if (p) p.textContent = '上传标注员导出的 .xlsx 结果文件，按比例或固定条数分层抽样，在工作台中逐条判定或直接修正，最后导出含质检记录与汇总表的结果文件。';
        if (btn) btn.innerHTML = '上传待质检 Excel <span aria-hidden="true">↗</span>';
      }
      const demoBtn = $('#import-view [data-action="demo"]');
      if (demoBtn) {
        demoBtn.textContent = '体验质检示例（自动抽样）';
        demoBtn.title = '载入一份已标注完成的示例数据，直接生成抽检批次';
      }
      const download = $('#import-view .import-support a[download]');
      const sample = samples();
      if (download && sample) {
        download.href = sample.download;
        download.textContent = '下载已标注示例 Excel';
      }
      const modes = $('#import-view .import-modes');
      if (modes) {
        modes.hidden = false;
        const otherHref = app.kind === 'video' ? '文生图工作台.html?mode=qc' : '视频标注工作台.html?mode=qc';
        const otherTitle = app.kind === 'video' ? '切换到文生图标注质检' : '切换到视频标注质检';
        modes.innerHTML = `
          <a class="import-mode-card" href="${otherHref}"><strong>${otherTitle} <span>→</span></strong><span>统一抽样、判定与质检报告导出流程</span></a>
          <a class="import-mode-card qc-card-link" href="质检.html"><strong>返回质检总台 <span>→</span></strong><span>查看判定标准、问题类型说明或切换质检员账号</span></a>`;
      }
    
        return;
      }
      const hero = $('#import-view .upload-hero');
      if (hero) hero.innerHTML = `<span class="eyebrow">QUALITY CHECK · ${KIND_NAMES[app.kind] || '标注'}</span><h1>上传标注结果，开始抽检质检。</h1><p class="muted">导入标注员导出的 Excel，按比例或条数抽样，逐条判定通过、修改后通过或驳回，最后导出质检结果。</p>`;
      const summary = $('#import-view .side-summary');
      const demoButton = $('#import-view [data-action="demo"]'); if (demoButton) { demoButton.textContent = '体验质检示例'; demoButton.title = '载入一份已标注的示例结果，直接生成抽检批次'; }
      const download = $('#import-view .upload-buttons a[download]'); const sample = samples();
      if (download && sample) { download.href = sample.download; download.textContent = '下载质检示例'; }
      if (summary) summary.innerHTML = `<h3>质检四步</h3>${[['上传标注结果','核对列映射，与标注时一致。'],['设置抽检','按比例、条数或全检，可按任务类型分层。'],['逐条判定','通过、修改后通过或驳回，记录问题类型与意见。'],['导出质检结果','原表写回修改，并追加质检记录与汇总表。']].map((step,index)=>`<div class="step"><b>${index+1}</b><div><strong>${step[0]}</strong><p>${step[1]}</p></div></div>`).join('')}`;
    }

    // -------- 映射之后：恢复已有批次或进入抽检设置
    function afterMapping() {
      const stored = load();
      const fromDemo = demoPending; demoPending = false;
      if (LIVE) {
        batch = stored?.live && stored.hash === app.hash() && stored.sheet === app.sheetName() ? stored : { live:true, hash:app.hash(), sheet:app.sheetName(), fileName:app.fileName(), reviewer:session.name, settings:{...DEFAULT_SETTINGS,mode:'all',onlyDone:false,stratify:false}, sample:[], records:{}, createdAt:now() };
        batch.reviewer = session.name; syncSample(); save(); showList(); return;
      }
      if (!stored?.live && stored?.hash === app.hash() && stored.sheet === app.sheetName()) { batch = stored; showList(); app.toast(fromDemo ? '已打开质检示例，并恢复上次的质检进度。' : '已恢复该文件的质检进度。'); }
      else if (fromDemo) { batch = null; createBatch({...DEFAULT_SETTINGS,mode:app.kind === 'text' ? 'all' : 'ratio',ratio:50,seed:20261208}); showList(); app.toast(`已载入质检示例，共 ${batch.sample.length} 条。点“开始质检”逐条判定。`,{duration:7000}); }
      else { batch = null; showSetup(); }
    }

    // 质检示例：载入内嵌的已标注结果，自动映射并生成抽检批次，直接进入抽检任务。
    let demoPending = false;
    const samples = () => window.FRAMEWORDS_QC_SAMPLES?.[app.kind];
    async function runDemo() {
      const sample = samples();
      if (!sample) { app.toast('质检示例数据未加载，请确认 prototype/qc_samples.js 存在。'); return; }
      await app.loadWorkbook(Uint8Array.from(atob(sample.data),(char)=>char.charCodeAt(0)),sample.fileName,sample.base);
      if (!app.hasWorkbook() || app.hash() === undefined) return;
      demoPending = true;
      app.confirmMapping();
      demoPending = false;
    }
    document.addEventListener('click',(event)=>{
      if (!event.target.closest('[data-action="demo"]')) return;
      event.preventDefault(); event.stopImmediatePropagation(); runDemo();
    },true);
    if (new URLSearchParams(location.search).get('demo') === '1') setTimeout(runDemo,0);

    function createBatch(settings) {
      const sample = drawSample(candidates(settings),app.typeOf,app.typeNames,settings);
      batch = { hash:app.hash(), sheet:app.sheetName(), fileName:app.fileName(), reviewer:session.name, settings:{...settings}, sample, records:{}, createdAt:now() };
      save();
    }

    function showSetup(settings = batch?.settings) {
      settings = {...DEFAULT_SETTINGS,...settings};
      if (!settings.seed) settings.seed = Math.floor(Math.random()*900000)+100000;
      app.showView('list');
      const all = app.taskRows();
      const done = all.filter(app.isAnnotated);
      const render = () => {
        const pool = candidates(settings);
        const {plan,n} = planSample(pool,app.typeOf,app.typeNames,settings);
        const planned = plan ? [...plan.values()].reduce((sum,item)=>sum+item.take,0) : n;
        const typeRows = app.typeNames.concat([...new Set(all.map(app.typeOf))].filter(type=>!app.typeNames.includes(type))).map(type=>{
          const total = all.filter(row=>app.typeOf(row) === type).length;
          const inPool = pool.filter(row=>app.typeOf(row) === type).length;
          const take = plan ? plan.get(type)?.take || 0 : '—';
          return total ? `<tr><td>${esc(type)}</td><td>${total}</td><td>${inPool}</td><td><strong>${take}</strong></td></tr>` : '';
        }).join('');
        $('#list-view').innerHTML = `<div class="page-title"><div><span class="eyebrow">QUALITY CHECK · 抽检设置</span><h1>设置本次抽检范围。</h1><p class="muted">${esc(app.fileName())} · 共 ${all.length} 条标注，其中已标注 ${done.length} 条。质检只检查标注员已经完成的条目。</p></div><button data-action="mapping">调整映射</button></div>
        <div class="qc-setup">
          <section class="qc-card"><h3>抽检方式</h3>
            <div class="qc-mode-options">${[['ratio','按比例'],['count','固定条数'],['all','全检']].map(([value,label])=>`<label class="qc-radio"><input type="radio" name="qc-mode" value="${value}" ${settings.mode === value ? 'checked' : ''}>${label}</label>`).join('')}</div>
            <div class="qc-field-row">${settings.mode === 'ratio' ? `<label>抽检比例 <input type="number" id="qc-ratio" min="1" max="100" value="${settings.ratio}"> %</label>` : settings.mode === 'count' ? `<label>抽检条数 <input type="number" id="qc-count" min="1" value="${settings.count}"> 条</label>` : '<span class="muted">全检：范围内的条目全部进入质检。</span>'}</div>
            <label class="qc-check"><input type="checkbox" id="qc-only-done" ${settings.onlyDone ? 'checked' : ''}>只抽“已标注”的条目</label>
            <label class="qc-check"><input type="checkbox" id="qc-stratify" ${settings.stratify ? 'checked' : ''} ${settings.mode === 'all' ? 'disabled' : ''}>按任务类型分层抽样（每类至少1条）</label>
            <label class="qc-check"><input type="checkbox" id="qc-reject-status" ${settings.writeRejectStatus ? 'checked' : ''}>导出时把驳回条目的标注状态写为“质检驳回”</label>
            <div class="qc-field-row"><label>抽样编号 <input type="number" id="qc-seed" value="${settings.seed}"></label><button data-qc-action="reseed">换一批</button></div><p class="qc-hint">抽样编号决定抽中哪几条：编号不变，抽出的条目就不变，方便复核；点“换一批”会抽出另一批。</p>
          </section>
          <section class="qc-card"><h3>预计抽检 <strong class="qc-big">${planned}</strong> 条 <span class="muted">（范围内 ${pool.length} 条，占 ${pct(planned,pool.length)}）</span></h3>
            <table class="qc-table"><thead><tr><th>任务类型</th><th>全部</th><th>抽检范围</th><th>抽取</th></tr></thead><tbody>${typeRows}</tbody></table>
            ${!pool.length ? `<div class="qc-warning"><strong>这份表格里还没有标完的条目，所以抽不到数据。</strong><br>质检用来检查标注员已经完成的结果：请上传标注员导出的 Excel（标注状态为“已标注”）。${done.length ? '' : `<div class="qc-warning-actions"><button data-qc-action="demo-load">体验质检示例</button>${settings.onlyDone ? '<button data-qc-action="all-rows">仍要检查未标注的条目</button>' : ''}</div>`}</div>` : ''}
            <div class="qc-actions"><button data-action="import">重新选择文件</button><button class="primary" data-qc-action="generate" ${pool.length ? '' : 'disabled'}>生成抽检批次 →</button></div>
          </section>
        </div>`;
      };
      const read = () => {
        settings.mode = $('[name="qc-mode"]:checked')?.value || settings.mode;
        if ($('#qc-ratio')) settings.ratio = Math.min(100,Math.max(1,Number($('#qc-ratio').value) || 1));
        if ($('#qc-count')) settings.count = Math.max(1,Math.floor(Number($('#qc-count').value) || 1));
        settings.onlyDone = $('#qc-only-done').checked; settings.stratify = $('#qc-stratify').checked; settings.writeRejectStatus = $('#qc-reject-status').checked;
        settings.seed = Math.floor(Number($('#qc-seed').value)) || settings.seed;
      };
      setupHandlers.read = () => { read(); render(); };
      setupHandlers.allRows = () => { read(); settings.onlyDone = false; render(); };
      setupHandlers.reseed = () => { read(); settings.seed = Math.floor(Math.random()*900000)+100000; render(); };
      setupHandlers.generate = () => {
        read();
        const decidedCount = batch ? counts(batch.sample).decided : 0;
        if (decidedCount && !confirm(`重新生成会清空已完成的 ${decidedCount} 条判定（已改的标注内容保留）。继续？`)) return;
        createBatch(settings); showList(); app.toast(`已生成抽检批次：${batch.sample.length} 条。`);
      };
      render();
    }
    const setupHandlers = {};

    // -------- 抽检任务列表
    function showList() {
      if (!batch) { showSetup(); return; }
      syncSample();
      app.showView('list'); updateProgress();
      const c = counts(batch.sample);
      const types = [...new Set(batch.sample.map(typeName))];
      const rows = batch.sample.filter(row=>{ const verdict = verdictOf(row); return filter === '全部' || (filter === '待质检' ? !verdict : VERDICTS[verdict]?.label === filter); });
      const s = batch.settings;
      const heading = batch.live
        ? `<div class="page-title"><div><span class="eyebrow">LIVE QC · 实时质检</span><h1>和标注员同时查看、判定同一份数据。</h1><p class="muted">${esc(app.fileName())} · 标注员表中的 ${c.total} 条都可以判定；对方每保存一条，这里实时更新。你修改的内容和判定也会实时出现在标注员的工作台。</p></div><div class="qc-title-actions">${columnsButton()}</div></div>${liveLink()?.bannerMarkup() || ''}`
        : `<div class="page-title"><div><span class="eyebrow">QUALITY CHECK · 抽检任务</span><h1>逐条判定本批抽检条目。</h1><p class="muted">${esc(app.fileName())} · ${s.mode === 'all' ? '全检' : s.mode === 'ratio' ? `按比例 ${s.ratio}%` : `固定 ${s.count} 条`}${s.stratify && s.mode !== 'all' ? ' · 按类型分层' : ''} · 抽样编号 ${s.seed} · 抽检 ${c.total} 条 · 生成于 ${esc(batch.createdAt)}</p></div><div class="qc-title-actions">${columnsButton()}<button data-qc-action="setup">调整抽样</button><button data-action="mapping">调整映射</button></div></div>`;
      $('#list-view').innerHTML = `${heading}
      ${statCards(c)}
      <div class="qc-card qc-type-card"><table class="qc-table"><thead><tr><th>任务类型</th><th>抽检</th><th>已判定</th><th>通过</th><th>修改后通过</th><th>驳回</th><th>合格率</th></tr></thead><tbody>${types.map(type=>{ const t = counts(batch.sample.filter(row=>typeName(row) === type)); return `<tr><td>${esc(type)}</td><td>${t.total}</td><td>${t.decided}</td><td>${t.pass}</td><td>${t.fixed}</td><td>${t.reject}</td><td>${pct(t.qualified,t.decided)}</td></tr>`; }).join('')}</tbody></table></div>
      <div class="task-list-top"><div class="task-filters">${['全部','待质检','通过','修改后通过','驳回'].map(name=>`<button data-qc-filter="${name}" class="${filter === name ? 'active' : ''}">${name}</button>`).join('')}</div><div class="qc-title-actions"><button class="primary" data-qc-action="continue" ${c.pending ? '' : 'disabled'}>${c.decided ? '继续质检' : '开始质检'} →</button><button data-action="preview">质检报告 / 导出</button></div></div>
      <div class="task-table-wrap"><table class="task-table qc-items"><thead><tr><th>序号</th><th>原表行</th><th>${esc(app.groupNoun)}</th><th>任务类型</th>${batch.live ? '<th>标注</th>' : ''}<th>判定</th><th>问题类型 / 意见</th><th>操作</th></tr></thead><tbody>${rows.map(row=>{ const item = record(row); const verdict = verdictOf(row); return `<tr class="${batch.live && liveLink()?.rowMarker(row) ? 'live-row' : ''}"><td>${batch.sample.indexOf(row)+1}</td><td>第${row}行 ${batch.live ? liveLink()?.rowMarker(row) || '' : ''}</td><td class="qc-group-cell" title="${esc(groupTitle(row))}">${esc(groupTitle(row))}</td><td>${esc(typeName(row))}</td>${batch.live ? `<td>${app.isAnnotated(row) ? '<span class="qc-badge pass">已保存</span>' : '<span class="qc-badge pending">未保存</span>'}</td>` : ''}<td>${verdictBadge(verdict)}${item?.decided && !verdict ? '<small class="qc-stale">判定后有改动</small>' : ''}</td><td class="qc-note-cell">${esc((item?.issues || []).join('、'))}${item?.comment ? `<small>${esc(item.comment)}</small>` : ''}</td><td><button data-row="${row}">${verdict ? '查看' : '质检'} →</button></td></tr>`; }).join('') || `<tr><td colspan="${batch.live ? 8 : 7}" class="empty">没有符合筛选的条目。</td></tr>`}</tbody></table></div>`;
    }
    const verdictBadge = (verdict) => verdict ? `<span class="qc-badge ${verdict}">${VERDICTS[verdict].icon} ${VERDICTS[verdict].label}</span>` : '<span class="qc-badge pending">待质检</span>';
    const statCards = (c) => `<div class="qc-stats">${[['待质检',c.pending,'pending'],['通过',c.pass,'pass'],['修改后通过',c.fixed,'fixed'],['驳回',c.reject,'reject'],['合格率',pct(c.qualified,c.decided),'rate'],['修改率',pct(c.fixed,c.decided),'rate']].map(([label,value,kind])=>`<div class="qc-stat ${kind}"><span>${label}</span><strong>${value}</strong></div>`).join('')}</div>`;

    // -------- 编辑区质检面板
    function decorateEditor() {
      if ($('#qc-panel-slot')) {
      const slot = $('#qc-panel-slot') || $('#editor-content');
      if (!slot) return;
      if ($('#qc-panel-slot')) {
        slot.innerHTML = `<section class="qc-panel" id="qc-panel">${panelMarkup(app.currentRow())}</section>`;
      } else {
        $('#qc-panel')?.remove();
        const panel = document.createElement('section'); panel.className = 'qc-panel'; panel.id = 'qc-panel';
        panel.innerHTML = panelMarkup(app.currentRow());
        slot.prepend(panel);
      }
      renderActions();
      updateProgress();
    
        return;
      }
      const row = app.currentRow();
      $('#editor-title').textContent = '质检';
      const content = $('#editor-content');
      const panel = document.createElement('section'); panel.className = 'qc-panel'; panel.id = 'qc-panel';
      panel.innerHTML = panelMarkup(row);
      content.prepend(panel);
      renderActions(); updateProgress();
    }
    function panelMarkup(row) {
      if (!batch) return '<p class="qc-warning">尚未生成抽检批次。</p>';
      syncSample();
      if (!isSampled(row)) return `<div class="qc-panel-head"><strong>质检判定</strong><span>原表第${row}行</span></div><p class="qc-muted-note">这条标注不在本次抽检范围内，内容仅供对照参考。</p><button data-qc-action="add-sample">加入本次抽检</button>`;
      const item = record(row) || {}; const changes = app.rowChanges(row); const index = batch.sample.indexOf(row);
      const stale = item.decided && item.signature !== signature(row);
      return `<div class="qc-panel-head"><strong>质检判定</strong><span>${batch.live ? '实时质检' : '抽检'}第 ${index+1}/${batch.sample.length} 条 · 原表第${row}行 · ${esc(typeName(row))}${batch.live ? ` · 标注员${app.isAnnotated(row) ? '已保存' : '未保存'}` : ''}</span></div>
        ${stale ? '<p class="qc-warning">提交判定后又修改了标注内容，请重新确认判定并提交。</p>' : ''}
        <div class="qc-verdicts" role="radiogroup" aria-label="质检判定">${Object.entries(VERDICTS).map(([key,value])=>`<button type="button" role="radio" aria-checked="${item.verdict === key}" class="qc-verdict ${key} ${item.verdict === key ? 'chosen' : ''}" data-qc-verdict="${key}">${value.icon} ${value.label}</button>`).join('')}</div>
        <div class="qc-changes">${changes.length ? `<div class="qc-changes-head"><span>质检员已修改 ${changes.length} 个字段</span>${batch.live ? '' : '<button type="button" data-qc-action="revert">撤销全部修改</button>'}</div>${changes.map(change=>`<div class="qc-change"><b>${esc(change.label)}</b><del>${esc(change.original) || '（空）'}</del><ins>${esc(change.value) || '（空）'}</ins></div>`).join('')}` : '<span class="qc-muted-note">直接在下方修改标注内容，系统会记录原值和修改后的值。</span>'}</div>
        <details class="qc-feedback"${item.verdict === 'reject' || item.verdict === 'fixed' || item.issues?.length || item.comment || item.error ? ' open' : ''}>
        <summary>问题类型与质检意见${item.verdict === 'reject' ? '（必填）' : '（选填）'}</summary>
        <div class="qc-issues"><span>问题类型${item.verdict === 'reject' ? '（驳回必选）' : '（可多选）'}</span><div>${issueTypes.map(issue=>`<button type="button" class="qc-issue ${(item.issues || []).includes(issue) ? 'chosen' : ''}" data-qc-issue="${esc(issue)}">${esc(issue)}</button>`).join('')}</div></div>
        <textarea id="qc-comment" placeholder="质检意见：写明问题和修改要求（驳回时必填）">${esc(item.comment || '')}</textarea>
        <div class="qc-columns-row">${columnsButton()}</div>
        </details>
        ${item.error ? `<span class="field-error">⚠ ${esc(item.error)}</span>` : ''}
        ${item.decided && !stale ? `<p class="qc-decided">${verdictBadge(item.verdict)} 已提交 · ${esc(item.reviewer || '')} · ${esc(item.at || '')}</p>` : ''}
        `;
    }
    function refreshPanel() { const panel = $('#qc-panel'); if (panel) panel.innerHTML = panelMarkup(app.currentRow()); renderActions(); updateProgress(); }
    function renderActions() {
      if ($('#insp-foot')) {
      const foot = $('#insp-foot');
      if (!foot) return;
      const row = app.currentRow();
      if (!batch || !isSampled(row)) {
        foot.innerHTML = `<button type="button" class="tiny" data-qc-action="back-list">← 返回抽检任务</button><span class="top-spacer"></span>${batch ? '<button type="button" class="primary" data-qc-action="add-sample">加入本次抽检</button>' : ''}`;
        return;
      }
      const verdict = verdictOf(row);
      foot.innerHTML = `
        <span class="record-save-state ${verdict ? 'saved' : ''}"><i></i><span>${verdict ? VERDICTS[verdict].label : '待质检'}</span></span>
        <span class="top-spacer"></span>
        <button type="button" class="tiny" data-action="validate" id="validation-count">检查</button>
        <button type="button" class="tiny" data-qc-action="prev" title="上一条抽检条目">‹ 上一条</button>
        <button type="button" class="primary" data-qc-action="submit" title="Ctrl+Enter">提交判定 <kbd>${window.FramewordsFlow.saveKeys}</kbd></button>`;
    
        return;
      }
      const row = app.currentRow();
      if (!batch || !isSampled(row)) { $('#record-actions').innerHTML = `<button data-qc-action="back-list">返回抽检任务</button>`; return; }
      const verdict = verdictOf(row);
      $('#record-actions').innerHTML = `<button data-qc-action="prev" title="上一条抽检条目">‹ 上一条</button><button class="primary" data-qc-action="submit" title="Ctrl+Enter">提交判定并下一条</button><span class="record-save-state ${verdict ? 'saved' : ''}"><i></i><span>${verdict ? VERDICTS[verdict].label : '待质检'}</span></span>`;
    }
    function updateRecord(row, patch) {
      const previous = record(row) || {};
      const changed = Object.keys(patch).some(key => previous[key] !== patch[key]);
      batch.records[row] = {...previous, ...patch, decided:changed ? false : previous.decided, error:''};
      save();
      if (changed && previous.decided) app.refreshHeader?.();
    }
    function step(offset) {
      const index = batch.sample.indexOf(app.currentRow());
      const row = batch.sample[index+offset];
      if (row !== undefined) app.openRow(row); else app.toast(offset > 0 ? '已经是最后一条抽检条目。' : '已经是第一条抽检条目。');
    }
    function nextPending(from) {
      syncSample();
      const start = batch.sample.indexOf(from);
      return [...batch.sample.slice(start+1), ...batch.sample.slice(0, Math.max(0,start))].find(row => !verdictOf(row));
    }
    function saveOnly() {
      if (batch && save() && app.saveDraft()) app.toast('已保留质检草稿，按 Ctrl+Enter 提交判定。');
    }
    function jumpPending() {
      if (!batch) return;
      const next = nextPending(app.currentRow());
      if (next === undefined) { app.toast('本批没有其他待审任务。'); return; }
      if (save() && app.saveDraft()) app.openRow(next);
    }
    function submit() {
      const row = app.currentRow();
      if (!batch || !isSampled(row)) return;
      const item = record(row) || {}; const changes = app.rowChanges(row);
      let verdict = item.verdict;
      const fail = (message, selector = '.qc-verdict') => {
        batch.records[row] = {...item,error:message};
        save(); refreshPanel(); app.toast(message);
        window.FramewordsFlow.locate($(selector) || $('#qc-panel .field-error'));
      };
      if (!verdict) return fail('请先选择判定结果：通过、修改后通过或驳回。');
      if (verdict === 'pass' && changes.length) { verdict = 'fixed'; app.toast('已修改标注内容，判定自动改为“修改后通过”。'); }
      if (verdict === 'fixed' && !changes.length) return fail('没有修改任何字段。内容无误请选“通过”，需要标注员返工请选“驳回”。');
      if (verdict === 'reject' && !(item.issues || []).length) return fail('驳回需要至少选择一个问题类型。', '.qc-issue');
      if (verdict === 'reject' && !String(item.comment || '').trim()) return fail('驳回需要填写质检意见，说明问题和修改要求。', '#qc-comment');
      if (verdict !== 'reject') { const issues = app.validate(row); if (issues.length) return fail(`标注内容未通过校验：${issues.map(issue=>issue.message).slice(0,2).join('；')}。请修改后通过或驳回。`, `[data-field="${issues[0].role}"]`); }
      batch.records[row] = {...item,verdict,decided:true,signature:signature(row),changed:changes.map(change=>change.label),reviewer:session.name,at:now(),error:''};
      writeColumns(row,batch.records[row]);
      if (!save() || !app.saveDraft()) return;
      publish();
      const next = nextPending(row);
      if (next !== undefined) app.openRow(next);
      else { refreshPanel(); app.rerender(); app.toast('本批抽检条目已全部判定，可以打开质检报告导出结果。'); }
    }

    // -------- 质检报告与导出
    function showReport() {
      if (!batch) { showSetup(); return; }
      syncSample();
      app.showView('preview'); updateProgress();
      const c = counts(batch.sample);
      const decidedRows = batch.sample.filter(verdictOf);
      const issueCount = new Map(issueTypes.map(issue=>[issue,0]));
      decidedRows.forEach(row=>(record(row).issues || []).forEach(issue=>issueCount.set(issue,(issueCount.get(issue) || 0)+1)));
      const maxIssue = Math.max(1,...issueCount.values());
      const rejected = decidedRows.filter(row=>verdictOf(row) === 'reject');
      const changes = batch.sample.flatMap(row=>app.rowChanges(row).map(change=>({row,...change})));
      const types = [...new Set(batch.sample.map(typeName))];
      $('#preview-view').innerHTML = `<span class="eyebrow">QUALITY CHECK · 质检报告</span><h1>本批质检结果</h1><p class="muted">${esc(app.fileName())} · 质检员 ${esc(batch.reviewer)} · 抽检 ${c.total} 条，已判定 ${c.decided} 条</p>
        ${statCards(c)}
        <div class="qc-report-grid">
          <section class="qc-card"><h3>按任务类型</h3><table class="qc-table"><thead><tr><th>任务类型</th><th>抽检</th><th>通过</th><th>修改后通过</th><th>驳回</th><th>合格率</th></tr></thead><tbody>${types.map(type=>{ const t = counts(batch.sample.filter(row=>typeName(row) === type)); return `<tr><td>${esc(type)}</td><td>${t.total}</td><td>${t.pass}</td><td>${t.fixed}</td><td>${t.reject}</td><td>${pct(t.qualified,t.decided)}</td></tr>`; }).join('')}</tbody></table></section>
          <section class="qc-card"><h3>问题类型分布</h3>${[...issueCount.entries()].map(([issue,count])=>`<div class="qc-bar"><span>${esc(issue)}</span><i style="--w:${count/maxIssue*100}%"></i><b>${count}</b></div>`).join('')}</section>
        </div>
        <section class="qc-card"><h3>驳回条目 <span class="muted">${rejected.length} 条，需标注员返工</span></h3>${rejected.length ? `<table class="qc-table"><thead><tr><th>原表行</th><th>${esc(app.groupNoun)}</th><th>任务类型</th><th>问题类型</th><th>质检意见</th></tr></thead><tbody>${rejected.map(row=>`<tr><td><button class="link-button" data-row="${row}">第${row}行</button></td><td>${esc(groupTitle(row))}</td><td>${esc(typeName(row))}</td><td>${esc((record(row).issues || []).join('、'))}</td><td>${esc(record(row).comment)}</td></tr>`).join('')}</tbody></table>` : '<p class="muted">没有驳回条目。</p>'}</section>
        <section class="qc-card"><h3>质检修改 <span class="muted">${changes.length} 个单元格，导出时写回原表</span></h3>${changes.length ? `<table class="qc-table"><thead><tr><th>单元格</th><th>字段</th><th>原内容</th><th>修改为</th></tr></thead><tbody>${changes.map(change=>`<tr><td>${esc(change.address)}</td><td>${esc(change.label)}</td><td><del>${esc(change.original) || '（空）'}</del></td><td><ins>${esc(change.value) || '（空）'}</ins></td></tr>`).join('')}</tbody></table>` : '<p class="muted">质检员没有修改标注内容。</p>'}</section>
        <p class="export-foot">导出文件包含：原工作簿全部内容（质检修改写回对应单元格）${batch.settings.writeRejectStatus ? '、驳回条目的标注状态改为“质检驳回”' : ''}，并在末尾新增“质检记录”“质检汇总”两张工作表。原有工作表、公式和样式保持不变。</p>
        <div class="export-actions">${c.pending ? `<span class="qc-warning-inline">还有 ${c.pending} 条未判定</span><button data-qc-action="continue">继续质检</button>` : ''}<button data-qc-action="back-list">返回抽检任务</button><button class="primary" data-qc-action="export" ${c.pending ? 'disabled' : ''}>导出质检结果 Excel</button></div>`;
    }

    function exportResult() {
      syncSample();
      const c = counts(batch.sample);
      if (c.pending) { app.toast(`还有 ${c.pending} 条未判定，请先完成质检。`); return; }
      try {
        const rejectPatches = batch.settings.writeRejectStatus ? batch.sample.filter(row=>verdictOf(row) === 'reject').map(row=>app.statusPatch(row,'质检驳回')).filter(Boolean) : [];
        const parts = app.buildExportParts(rejectPatches);
        const head = ['序号','工作表','原表行',app.groupNoun,'任务类型','质检结果','问题类型','质检意见','修改字段','修改前','修改后','质检员','质检时间'];
        const recordRows = batch.sample.map((row,index)=>{
          const item = record(row); const changes = app.rowChanges(row);
          return [index+1,app.sheetName(),row,groupTitle(row),typeName(row),VERDICTS[item.verdict].label,(item.issues || []).join('、'),item.comment || '',changes.map(change=>change.label).join('、'),changes.map(change=>`${change.label}：${change.original}`).join('\n'),changes.map(change=>`${change.label}：${change.value}`).join('\n'),item.reviewer || '',item.at || ''];
        });
        const s = batch.settings;
        const summary = [['项目','内容'],['质检文件',app.fileName()],['数据类型',KIND_NAMES[app.kind] || app.kind],['数据工作表',app.sheetName()],['质检员',batch.reviewer],['抽样方式',s.mode === 'all' ? '全检' : s.mode === 'ratio' ? `按比例 ${s.ratio}%` : `固定 ${s.count} 条`],['分层抽样',s.stratify && s.mode !== 'all' ? '按任务类型' : '否'],['抽检范围',s.onlyDone ? '已标注条目' : '全部条目'],['抽样编号',s.seed],['数据总数',app.taskRows().length],['抽检条数',c.total],['通过',c.pass],['修改后通过',c.fixed],['驳回',c.reject],['合格率',pct(c.qualified,c.decided)],['生成时间',now()],[],['任务类型','抽检','通过','修改后通过','驳回','合格率']];
        for (const type of [...new Set(batch.sample.map(typeName))]) { const t = counts(batch.sample.filter(row=>typeName(row) === type)); summary.push([type,t.total,t.pass,t.fixed,t.reject,pct(t.qualified,t.decided)]); }
        addSheets(parts,[{name:'质检记录',xml:sheetXml([head,...recordRows],[6,12,8,28,14,12,24,40,18,36,36,10,20])},{name:'质检汇总',xml:sheetXml(summary,[16,40,10,12,10,10])}]);
        const bytes = fflate.zipSync(parts,{level:1});
        const url = URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
        const anchor = document.createElement('a'); anchor.href = url; anchor.download = app.fileName().replace(/\.xlsx$/i,'').replace(/_标注结果$/,'')+'_质检结果.xlsx'; anchor.click();
        setTimeout(()=>URL.revokeObjectURL(url),30000);
        app.toast('已生成质检结果 Excel，请在浏览器下载列表确认保存。');
      } catch (error) { app.toast(`导出失败：${error.message}`); }
    }

    // -------- 事件
    document.addEventListener('click',(event)=>{
      const target = event.target.closest('[data-qc-action],[data-qc-verdict],[data-qc-issue],[data-qc-filter]');
      if (!target) return;
      const row = app.currentRow();
      if (target.dataset.qcVerdict) { updateRecord(row,{verdict:target.dataset.qcVerdict}); refreshPanel(); return; }
      if (target.dataset.qcIssue) { const issues = new Set(record(row)?.issues || []); issues.has(target.dataset.qcIssue) ? issues.delete(target.dataset.qcIssue) : issues.add(target.dataset.qcIssue); updateRecord(row,{issues:[...issues]}); refreshPanel(); return; }
      if (target.dataset.qcFilter) { filter = target.dataset.qcFilter; showList(); return; }
      const actions = {
        logout:() => { event.preventDefault(); logout(); location.href = '质检.html'; },
        reseed:() => setupHandlers.reseed?.(), 'all-rows':() => setupHandlers.allRows?.(), 'demo-load':runDemo, generate:() => setupHandlers.generate?.(), setup:() => showSetup(),
        continue:() => { const next = batch.sample.find(item=>!verdictOf(item)) ?? batch.sample[0]; if (next !== undefined) app.openRow(next); },
        'back-list':showList, prev:() => step(-1), submit, export:exportResult, 'add-columns':addColumns,
        revert:() => { if (confirm('撤销本条所有质检修改，恢复标注员的原始内容？')) { app.revertRow(row); app.rerender(); } },
        'add-sample':() => { batch.sample = [...new Set([...batch.sample,row])].sort((a,b)=>a-b); save(); app.rerender(); app.toast('已加入本次抽检。'); }
      };
      actions[target.dataset.qcAction]?.();
    });
    document.addEventListener('input',(event)=>{
      if (event.target.id === 'qc-comment') {
        const row = app.currentRow();
        const wasSubmitted = record(row)?.decided;
        updateRecord(row, {comment:event.target.value});
        $('#qc-panel .field-error')?.remove();
        if (wasSubmitted) { $('#qc-panel .qc-decided')?.remove(); renderActions(); updateProgress(); }
      }
      else if (event.target.closest('#editor-content') && !event.target.closest('#qc-panel')) queueMicrotask(()=>{ const panel = $('#qc-panel .qc-changes'); if (panel) refreshPanel(); });
    });
    document.addEventListener('change',(event)=>{ if (event.target.closest('#list-view .qc-setup')) setupHandlers.read?.(); });

    return {
      decorateImport, afterMapping, showList, showReport, decorateEditor, renderActions, submit, saveOnly, jumpPending, isLive:() => !!LIVE,
      isSampled:(row)=>isSampled(row), hasBatch:()=>!!batch,
      optionPrefix:(row)=>{ const verdict = verdictOf(row); return verdict ? VERDICTS[verdict].icon+' ' : isSampled(row) ? '○ ' : '· '; },
      groupProgress:(rows)=>{ const sampled = rows.filter(isSampled); return `抽检 ${sampled.filter(verdictOf).length}/${sampled.length} 已判定`; },
      statusTag:(row)=>isSampled(row) ? verdictBadge(verdictOf(row)) : '<span class="qc-badge out">非抽检</span>'
    };
  }

  window.FramewordsQC = { isQcMode, readSession, verifyPassword, passwordEnabled, login, logout, init, _planSample:planSample, _drawSample:drawSample };
})();
