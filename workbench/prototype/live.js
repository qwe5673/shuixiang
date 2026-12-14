/* 剪迹 · 标注与质检实时同步（视频、文生图工作台和质检入口共用）
 * 传输：页面由“实时同步服务”（live_server.py）打开时走局域网，多台电脑互通；
 *       否则用浏览器的 BroadcastChannel，同一台电脑同一浏览器的标签页之间互通。
 * 会话：标注端导入并确认映射后自动共享（可关闭）。质检端以 ?mode=qc&live=<会话> 打开，
 *       从标注端取得工作簿和当前进度，之后双方的修改逐格同步。
 * 消息：presence 在线与当前行 · discover 查找会话 · need-snapshot / snapshot 取工作簿
 *       ops 增量修改 · qc-records 质检判定 · leave 离开
 */
(() => {
  'use strict';
  const CHANNEL = 'jianji-live-v1';
  const NAME_KEY = 'framewords-annotator-name', SHARE_KEY = 'framewords-live-share';
  const HEARTBEAT = 3000, PEER_TIMEOUT = 10000;
  const VERDICT_LABELS = { pass:'通过', fixed:'修改后通过', reject:'驳回' };
  const esc = (value) => String(value ?? '').replace(/[&<>"']/g, (char) => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[char]));
  const uid = () => Math.random().toString(36).slice(2, 10) + Date.now().toString(36).slice(-4);
  const clone = (value) => value === undefined ? undefined : JSON.parse(JSON.stringify(value));
  const same = (a, b) => JSON.stringify(a ?? null) === JSON.stringify(b ?? null);
  const toBase64 = (bytes) => { let text = ''; for (let i = 0; i < bytes.length; i += 0x8000) text += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000)); return btoa(text); };
  const fromBase64 = (text) => Uint8Array.from(atob(text), (char) => char.charCodeAt(0));
  const store = { get:(key) => { try { return localStorage.getItem(key); } catch { return null; } }, set:(key, value) => { try { localStorage.setItem(key, value); } catch { /* 存不下不影响同步 */ } } };
  const clientId = uid();
  const tabKey = 'jianji-share-tab';
  let tabId = clientId;
  try {
    tabId = sessionStorage.getItem(tabKey) || clientId;
    sessionStorage.setItem(tabKey,tabId);
  } catch {}


  // ---------------------------------------------------------------- 传输
  const listeners = new Set();
  let transport = null, connecting = null, identity = () => ({});
  function emit(message) {
    if (!message || message.from === clientId || (message.to && message.to !== clientId)) return;
    for (const listener of listeners) { try { listener(message); } catch (error) { console.error('[live]', error); } }
  }
  function serverTransport() {
    let since = -1;
    (async () => {
      for (;;) {
        try {
          const data = await (await fetch(`live/poll?since=${since}`, { cache:'no-store' })).json();
          if (data.seq < since) since = -1; // 同步服务重启过
          else { since = data.seq; data.messages.forEach(emit); }
        } catch { await new Promise((resolve) => setTimeout(resolve, 2000)); }
      }
    })();
    return { kind:'server', label:'局域网同步服务（多台电脑互通）', send:(message) => fetch('live/send', { method:'POST', headers:{ 'Content-Type':'application/json' }, body:JSON.stringify(message) }).catch(() => {}) };
  }
  function localTransport() {
    let channel = null;
    try { channel = new BroadcastChannel(CHANNEL); channel.onmessage = (event) => emit(event.data); } catch { /* 浏览器不支持时只能单机使用 */ }
    return { kind:'local', label:channel ? '本机同步（同一浏览器的其他标签页）' : '当前浏览器不支持实时同步', send:(message) => { try { channel?.postMessage(message); } catch (error) { console.warn('[live]', error); } } };
  }
  function connect() {
    connecting ||= (async () => {
      if (/^https?:$/.test(location.protocol)) {
        try { if ((await (await fetch('live/ping', { cache:'no-store' })).json())?.service === 'framewords-live') return transport = serverTransport(); } catch { /* 不是同步服务，改用本机同步 */ }
      }
      return transport = localTransport();
    })();
    return connecting;
  }
  async function send(type, payload = {}) {
    const channel = await connect();
    channel.send({ id:uid(), t:type, from:clientId, at:Date.now(), ...identity(), ...payload });
  }

  // ---------------------------------------------------------------- 质检入口：查找正在共享的标注会话
  function discover(onChange) {
    const sessions = new Map();
    const publish = () => { const now = Date.now(); for (const [sid, item] of sessions) if (now - item.seen > PEER_TIMEOUT) sessions.delete(sid); onChange([...sessions.values()], transport); };
    listeners.add((message) => {
      if (message.t === 'leave' && message.role === 'annotator') { sessions.delete(message.sid); publish(); }
      if (message.t !== 'presence' || message.role !== 'annotator' || !message.sid) return;
      sessions.set(message.sid, { ...message, seen:Date.now() }); publish();
    });
    connect().then(() => { send('discover'); publish(); });
    setInterval(() => { send('discover'); publish(); }, HEARTBEAT);
  }

  // ---------------------------------------------------------------- 工作台接入
  function attach(app) {
    const $ = (selector) => document.querySelector(selector);
    const role = app.isQc ? 'qc' : 'annotator';
    const liveSid = app.isQc ? new URLSearchParams(location.search).get('live') : null;
    if (app.isQc && !liveSid) return null; // 导入方式的质检不参与实时同步
    const state = app.state;
    let name = role === 'qc' ? (window.FramewordsQC?.readSession()?.name || '质检员') : (store.get(NAME_KEY) || '未署名');
    let sharing = role === 'qc' || store.get(SHARE_KEY) !== 'off';
    identity = () => ({ role, name });

    const peers = new Map();           // 对方客户端 → 最近一次 presence
    let last = null, lastSid = null;   // 已同步给对方的状态（用于算增量）
    let applying = false, changeTimer = null, pendingRender = false;
    let loaded = !liveSid;             // 质检端：false → 'loading' → true
    const queued = [];                 // 质检端载入工作簿期间收到的增量
    let follow = true, followedRow = null, waitingSince = Date.now();
    let editors = {};                  // 单元格 → 最后修改者 { role, name }
    let feedback = {};                 // 标注端：行 → 质检判定
    let qcProgress = null;             // 质检端：本人的质检进度
    let lastRecords = null;

    const ready = () => !!state.workbook && !!state.config && !['import', 'mapping'].includes(app.view()) && loaded === true;
    const sid = () => liveSid || (ready() ? `${app.kind}-${state.workbook.hash.slice(0, 8)}-${encodeURIComponent(state.config.sheet)}-${tabId}` : null);
    const shared = () => ({ patches:state.patches, completed:state.completed, group:state[app.groupDoneKey], turnSaved:state.turnSaved, addedRows:state.addedRows, deletedRows:state.deletedRows, customTags:state.customTags || [], deletedTags:state.deletedTags || [], termEdits:state.termEdits, config:state.config });
    const ARRAYS = ['addedRows', 'deletedRows', 'customTags', 'deletedTags', 'termEdits', 'config'];
    const peerList = (peerRole) => { const now = Date.now(); return [...peers.values()].filter((peer) => peer.role === peerRole && now - peer.seen < PEER_TIMEOUT); };
    const annotator = () => peerList('annotator')[0] || null;
    const rowOfKey = (key) => Number(String(key).match(/(\d+)$/)?.[1]);

    // -------- 增量：本地修改 → 对方
    function diff() {
      const now = clone(shared()), prev = last || { patches:{}, completed:{} }, ops = {};
      const patches = {};
      for (const key of new Set([...Object.keys(now.patches), ...Object.keys(prev.patches || {})])) if (!same(now.patches[key], prev.patches?.[key])) patches[key] = now.patches[key] ?? null;
      if (Object.keys(patches).length) ops.patches = patches;
      if (role === 'annotator') { // 是否保存、是否完成由标注员决定，质检端只接收
        const completed = {};
        for (const key of new Set([...Object.keys(now.completed), ...Object.keys(prev.completed || {})])) if (!!now.completed[key] !== !!prev.completed?.[key]) completed[key] = !!now.completed[key];
        if (Object.keys(completed).length) ops.completed = completed;
        if (now.turnSaved && !same(now.turnSaved, prev.turnSaved)) ops.turnSaved = now.turnSaved;
        if (!same(now.group, prev.group)) ops.group = now.group;
      }
      for (const key of ARRAYS) if (!same(now[key], prev[key])) ops[key] = now[key];
      last = now;
      return Object.keys(ops).length ? ops : null;
    }
    function flush() {
      if (!sid() || !sharing) return;
      if (role === 'annotator' && !last && !peerList('qc').length) return;
      if (lastSid !== sid()) { lastSid = sid(); last = clone(shared()); return; } // 新会话：以当前状态为基线
      const ops = diff();
      if (!ops) return;
      const mine = { role, name }, changedBy = {};
      for (const key of Object.keys(ops.patches || {})) { editors[key] = mine; changedBy[key] = mine; }
      saveEditors();
      send('ops', { sid:sid(), ops, editors:changedBy });
    }
    function changed() {
      if (applying || loaded !== true) return;
      clearTimeout(changeTimer); changeTimer = setTimeout(flush, 120);
    }

    // -------- 增量：对方修改 → 本地
    function applyTo(target, ops, completionToo) {
      for (const [key, patch] of Object.entries(ops.patches || {})) { if (patch) target.patches[key] = clone(patch); else delete target.patches[key]; }
      if (completionToo) {
        for (const [key, done] of Object.entries(ops.completed || {})) { if (done) target.completed[key] = true; else delete target.completed[key]; }
        if (ops.turnSaved) target.turnSaved = clone(ops.turnSaved);
        if (ops.group) target.group = clone(ops.group);
      }
      for (const key of ARRAYS) if (ops[key] !== undefined) target[key] = clone(ops[key]);
    }
    function apply(message) {
      const ops = message.ops || {};
      const fieldsBefore = { ...(state.config?.fields || {}) };
      const view = shared();
      applying = true;
      try {
        applyTo(view, ops, role === 'qc');
        state[app.groupDoneKey] = view.group || {};
        if (view.turnSaved) state.turnSaved = view.turnSaved;
        for (const key of ARRAYS) state[key] = view[key];
        if (last) applyTo(last, ops, role === 'qc');
        for (const key of Object.keys(ops.patches || {})) editors[key] = message.editors?.[key] || { role:message.role, name:message.name };
        saveEditors();
        app.saveDraft();
      } finally { applying = false; }
      if (ops.config) announceColumns(fieldsBefore, ops.config.fields || {}, message);
      render(new Set(Object.keys(ops.patches || {}).map(rowOfKey)), !!(ops.addedRows || ops.deletedRows || ops.config || ops.customTags || ops.deletedTags));
    }
    function announceColumns(before, after, message) {
      const added = (app.qcRoles || []).filter((item) => !before[item] && after[item]);
      if (added.length) app.toast(`${message.role === 'qc' ? '质检员' : '标注员'} ${message.name} 新增了质检列：${added.map((item) => `${app.labels[item]}（${after[item]}列）`).join('、')}，已自动映射。`, { duration:7000 });
    }
    function render(rows, structural) {
      if (state.row && !app.taskRows().includes(state.row)) { app.showList(); app.toast('当前条目已被对方删除，已返回任务列表。'); return; }
      if (app.view() !== 'work') { if (['list', 'mapping'].includes(app.view())) app.refresh(); renderChip(); return; }
      const active = document.activeElement;
      const typing = !!active?.closest?.('#editor-panel,#inspector') && /^(INPUT|TEXTAREA|SELECT)$/.test(active.tagName) && active.type !== 'checkbox';
      if (!rows.has(state.row) && !structural) { app.refreshHeader(); renderChip(); return; }
      if (typing) { pendingRender = true; noteRemoteChange(); return; } // 正在输入时不打断，离开输入框后再刷新
      app.refresh(); renderChip();
    }
    function noteRemoteChange() {
      const card = $('#live-card');
      if (card && !card.querySelector('.live-pending')) card.insertAdjacentHTML('beforeend', '<p class="live-pending">对方刚修改了这一条，离开当前输入框后自动刷新。</p>');
    }
    document.addEventListener('focusout', () => {
      if (!pendingRender) return;
      setTimeout(() => {
        const active = document.activeElement;
        if (active?.closest?.('#editor-panel,#inspector') && /^(INPUT|TEXTAREA|SELECT)$/.test(active.tagName) && active.type !== 'checkbox') return;
        pendingRender = false; if (app.view() === 'work') app.refresh();
      }, 80);
    });

    const editorsKey = () => `framewords-live-editors-${sid()}`;
    const feedbackKey = () => `framewords-live-feedback-${sid()}`;
    function saveEditors() { if (sid()) store.set(editorsKey(), JSON.stringify(editors)); }
    function restoreSessionData() {
      try { editors = JSON.parse(store.get(editorsKey()) || '{}'); } catch { editors = {}; }
      try { feedback = role === 'annotator' ? JSON.parse(store.get(feedbackKey()) || '{}') : {}; } catch { feedback = {}; }
    }
    // 某格是否由质检员修改：已同步的看记录，尚未发出的本地修改算自己的。
    function editedByQc(key) {
      if (role === 'qc' && last && !same(state.patches[key], last.patches?.[key])) return true;
      return editors[key]?.role === 'qc';
    }

    // -------- 工作簿快照（质检端加入时）
    function sendSnapshot(to) {
      if (!ready() || !sharing || !state.workbook.bytes) return;
      if (lastSid !== sid()) { lastSid = sid(); last = clone(shared()); }
      send('snapshot', { sid:sid(), to, fileName:state.workbook.fileName, hash:state.workbook.hash, base:state.workbook.base || '', data:toBase64(state.workbook.bytes), shared:clone(shared()), editors });
    }
    async function loadSnapshot(message) {
      loaded = 'loading'; renderWaiting('已找到标注员，正在载入工作簿…');
      try {
        await app.loadWorkbook(fromBase64(message.data), message.fileName, message.base);
        if (!app.hasWorkbook() || state.workbook.hash !== message.hash) throw new Error('工作簿读取失败');
        const view = message.shared;
        applying = true;
        try {
          state.patches = view.patches || {}; state.completed = view.completed || {}; state[app.groupDoneKey] = view.group || {};
        if (view.turnSaved) state.turnSaved = view.turnSaved;
          for (const key of ARRAYS) state[key] = view[key];
          state.restoreImportedStatus = false;
          editors = message.editors || {};
          last = clone(shared()); lastSid = liveSid;
          loaded = true;
          app.saveDraft(); app.confirmMapping();
        } finally { applying = false; }
        queued.splice(0).filter((item) => item.at > message.at).forEach(apply);
        presence(); renderChip();
        app.toast(`已进入 ${message.name} 的实时会话：双方的修改会实时同步，你可以直接判定和修改。`, { duration:7000 });
      } catch (error) { loaded = false; renderWaiting(`载入失败：${error.message}。正在重试…`); }
    }
    function renderWaiting(text) {
      const view = $('#import-view');
      if (!view || loaded === true) return;
      const waited = Date.now() - waitingSince > 12000;
      view.innerHTML = `<div class="live-waiting"><span class="eyebrow">LIVE QC · 实时质检</span><h1>${esc(text)}</h1><p class="muted">会话 ${esc(liveSid)} · ${esc(transport?.label || '正在连接')}</p>${waited ? '<div class="qc-warning"><strong>还没有连上标注员。</strong><br>请确认：① 标注员已经打开工作台、导入表格并进入标注；② 标注员没有关闭“实时共享”；③ 不在同一台电脑时，双方都要通过“实时同步服务”显示的地址打开平台。</div>' : ''}<div class="qc-actions"><a class="button-link" href="质检.html">返回质检入口</a></div></div>`;
    }

    // -------- 在线状态
    function presence() {
      if (!sharing || !sid()) return;
      const row = app.view() === 'work' ? app.currentRow() : null;
      send('presence', { sid:sid(), kind:app.kind, fileName:state.workbook?.fileName || '', row, rowLabel:row ? app.rowLabel(row) : '', progress:state.workbook ? app.progress() : null, qc:qcProgress, columns:(app.qcRoles || []).filter((item) => state.config?.fields[item]).length });
    }
    function onPeer(message) {
      const before = peers.get(message.from);
      peers.set(message.from, { ...message, seen:Date.now() });
      if (!before) {
        app.toast(message.role === 'qc' ? `质检员 ${message.name} 进入了实时质检，可以看到你的标注进度。` : `标注员 ${message.name} 在线。`);
        if (role === 'qc' && message.role === 'annotator' && lastRecords) send('qc-records', { sid:sid(), records:lastRecords, progress:qcProgress }); // 标注员重新上线：补发判定
      }
      if (role === 'qc' && message.role === 'annotator' && follow && message.row && message.row !== followedRow) {
        followedRow = message.row;
        const active = document.activeElement;
        const typing = !!active?.closest?.('#editor-panel,#inspector') && /^(INPUT|TEXTAREA)$/.test(active.tagName);
        if (app.view() === 'work' && !typing && message.row !== app.currentRow() && app.taskRows().includes(message.row)) app.openRow(message.row);
      }
      if (before?.row !== message.row || !before || !same(before.qc, message.qc)) { renderChip(); decorateEditor(); if (app.view() === 'list' && role === 'qc' && before?.row !== message.row) app.refresh(); }
    }

    // -------- 质检判定：质检端 → 标注端
    function publishRecords(records, progress) {
      lastRecords = records; qcProgress = progress;
      if (loaded === true && sid()) { send('qc-records', { sid:sid(), records, progress }); presence(); }
    }
    function receiveRecords(message) {
      const previous = feedback;
      feedback = Object.fromEntries(Object.entries(message.records || {}).map(([row, item]) => [row, { ...item, reviewer:item.reviewer || message.name }]));
      store.set(feedbackKey(), JSON.stringify(feedback));
      const fresh = Object.keys(feedback).filter((row) => !same(feedback[row], previous[row]));
      if (fresh.length === 1) { const item = feedback[fresh[0]]; app.toast(`质检员 ${item.reviewer} 判定第${fresh[0]}行：${VERDICT_LABELS[item.verdict] || item.verdict}${item.comment ? `。意见：${item.comment}` : ''}`, { duration:8000 }); }
      renderChip(); decorateEditor(); if (app.view() === 'work') app.refreshHeader();
    }

    // -------- 界面：顶栏状态、面板、编辑区提示
    const chip = document.createElement('button');
    chip.type = 'button'; chip.id = 'live-chip'; chip.className = 'live-chip'; chip.dataset.liveAction = 'panel';
    const chipAnchor = $('.topbar #draft-status') || $('.topbar #ui-trigger') || $('.topbar .mode-switch') || $('.topbar .header-switch') || $('.topbar .avatar');
    if (chipAnchor) chipAnchor.before(chip); else $('.topbar')?.append(chip);
    const panel = document.createElement('div');
    panel.id = 'live-panel'; panel.setAttribute('popover', ''); panel.setAttribute('role', 'dialog'); panel.setAttribute('aria-label', '实时同步');
    document.body.append(panel);
    if (role === 'annotator') { const avatar = $('.topbar .avatar'); if (avatar && store.get(NAME_KEY)) { avatar.textContent = name.slice(0, 1); avatar.nextElementSibling.textContent = `标注员 · ${name}`; } }

    const feedbackCounts = () => { const items = Object.values(feedback); return { total:items.length, reject:items.filter((item) => item.verdict === 'reject').length }; };
    function renderChip() {
      let text, tone = 'on', detail = '';
      if (role === 'annotator' && !state.workbook) {
        chip.hidden = true;
        return;
      }
      chip.hidden = false;
      if (role === 'annotator') {
        const reviewers = peerList('qc');
        if (!sharing) { text = '○ 未共享'; tone = 'off'; }
        else if (!ready()) { text = '○ 待共享'; tone = 'off'; }
        else if (reviewers.length) { const peer = reviewers[0]; text = `● 质检 ${peer.name}${peer.row ? ` · 第${peer.row}行` : ''}`; detail = `质检员 ${peer.name} ${peer.row ? `正在看第${peer.row}行` : '在线'}${peer.qc ? `，已质检 ${peer.qc.decided}/${peer.qc.total}，驳回 ${peer.qc.reject}` : ''}`; tone = 'peer'; }
        else { const count = feedbackCounts(); text = `● 共享中${count.total ? ` · 反馈 ${count.total}` : ''}`; detail = '实时共享已开启，质检员可从质检入口跟随审阅'; }
      } else if (loaded !== true) { text = '◌ 连接标注员…'; tone = 'off'; }
      else { const peer = annotator(); text = peer ? `● 标注 ${peer.name}${peer.row ? ` · 第${peer.row}行` : ''}${follow ? ' · 跟随' : ''}` : '○ 标注员离线'; detail = peer ? `标注员 ${peer.name} ${peer.row ? `正在标注第${peer.row}行` : '在线，尚未打开条目'}${follow ? '，跟随中' : ''}` : ''; tone = peer ? 'peer' : 'off'; }
      chip.textContent = text; chip.className = `live-chip ${tone}`;
      chip.title = `${detail || text.replace(/^[●○◌] /, '')}（点击查看实时协作设置）`;
      if (panel.matches(':popover-open')) renderPanel();
    }
    function renderPanel() {
      const people = [...peerList('annotator'), ...peerList('qc')];
      const list = people.length ? people.map((peer) => `<li><b class="${peer.role}">${peer.role === 'qc' ? '质检员' : '标注员'}</b><span>${esc(peer.name)}</span><small>${peer.row ? `第${peer.row}行 ${esc(peer.rowLabel || '')}` : '未打开条目'}${peer.role === 'qc' && peer.qc ? ` · 已质检 ${peer.qc.decided}/${peer.qc.total}（驳回 ${peer.qc.reject}）` : ''}${peer.role === 'annotator' && peer.progress ? ` · 已保存 ${peer.progress.done}/${peer.progress.total}` : ''}</small>${peer.row && app.view() !== 'import' ? `<button type="button" data-live-action="goto" data-live-row="${peer.row}">查看</button>` : ''}</li>`).join('') : '<li class="empty">暂无其他人在线。</li>';
      const count = feedbackCounts();
      panel.innerHTML = `<div class="live-panel-head"><strong>实时同步</strong><button type="button" data-live-action="close">关闭</button></div>
        <p class="live-mode">连接方式：${esc(transport?.label || '正在连接…')}</p>
        ${role === 'annotator' ? `<label class="live-field">我的名字<input id="live-name" maxlength="20" value="${esc(name)}"></label><label class="live-check"><input type="checkbox" id="live-share" ${sharing ? 'checked' : ''}>共享我的标注进度，质检员可实时查看并质检</label>` : `<label class="live-check"><input type="checkbox" id="live-follow" ${follow ? 'checked' : ''}>跟随标注员：标注员切换条目时，我的编辑区同步切换</label>`}
        <h4>在线</h4><ul class="live-peers">${list}</ul>
        ${role === 'annotator' && count.total ? `<h4>质检反馈</h4><p class="live-mode">已收到 ${count.total} 条判定，其中驳回 ${count.reject} 条。打开对应条目可看到质检意见。</p>` : ''}
        <p class="live-help">${transport?.kind === 'server' ? '质检员在“质检入口 → 实时质检”中可以看到这个会话。' : '当前只能与本机同一浏览器的其他标签页同步。多台电脑协作：在一台电脑上双击“启动实时同步服务.bat”，所有人用它显示的地址打开平台。'}</p>`;
    }
    function decorateEditor() {
      const content = $('#editor-content');
      if (!content || app.view() !== 'work' || !state.row) return;
      $('#live-card')?.remove();
      const row = state.row, lines = [];
      if (role === 'annotator') {
        const watching = peerList('qc').filter((peer) => peer.row === row);
        if (watching.length) lines.push(`<p class="live-watch">👁 质检员 ${esc(watching.map((peer) => peer.name).join('、'))} 正在查看这一条，双方的修改实时同步。</p>`);
        const item = feedback[row], cells = app.qcCells ? app.qcCells(row) : {};
        if (item) lines.push(`<div class="live-feedback ${esc(item.verdict)}"><strong>质检结果：${esc(VERDICT_LABELS[item.verdict] || item.verdict)}</strong>${(item.issues || []).length ? `<span>问题类型：${esc(item.issues.join('、'))}</span>` : ''}${item.comment ? `<span>质检意见：${esc(item.comment)}</span>` : ''}${(item.changed || []).length ? `<span>质检员已修改：${esc(item.changed.join('、'))}</span>` : ''}<small>${esc(item.reviewer || '')} · ${esc(item.at || '')}</small></div>`);
        else if (cells.qcResult || cells.qcNote) lines.push(`<div class="live-feedback ${cells.qcResult === '驳回' ? 'reject' : cells.qcResult === '通过' ? 'pass' : 'fixed'}"><strong>质检结果：${esc(cells.qcResult || '—')}</strong>${cells.qcNote ? `<span>质检意见：${esc(cells.qcNote)}</span>` : ''}<small>${esc(cells.qcBy || '')}</small></div>`);
      } else {
        const peer = annotator();
        if (peer?.row === row) lines.push(`<p class="live-watch">✎ 标注员 ${esc(peer.name)} 正在标注这一条，内容实时同步；你也可以直接修改。</p>`);
        else if (peer?.row) lines.push(`<p class="live-watch away">标注员 ${esc(peer.name)} 正在标注第${peer.row}行 <button type="button" data-live-action="goto" data-live-row="${peer.row}">跳到这一条</button></p>`);
        else if (!peer) lines.push('<p class="live-watch away">标注员当前不在线，你的修改会在对方回来后同步。</p>');
      }
      if (!lines.length) return;
      const card = document.createElement('section'); card.id = 'live-card'; card.className = 'live-card'; card.innerHTML = lines.join('');
      content.prepend(card);
    }
    // 质检任务列表顶部的实时提示
    function bannerMarkup() {
      const peer = annotator();
      return `<div class="live-banner ${peer ? 'on' : 'off'}"><strong>${peer ? `● 标注员 ${esc(peer.name)} 在线` : '○ 标注员不在线'}</strong><span>${peer ? `${peer.row ? `正在标注第${peer.row}行 · ${esc(peer.rowLabel || '')}` : '还没有打开条目'}${peer.progress ? ` · 已保存 ${peer.progress.done}/${peer.progress.total} 条` : ''}` : '对方重新打开工作台后会自动恢复同步。'}</span>${peer?.row ? `<button type="button" class="primary" data-live-action="goto" data-live-row="${peer.row}">查看标注员正在标的这一条 →</button>` : ''}<label class="live-check"><input type="checkbox" id="live-follow" ${follow ? 'checked' : ''}>跟随标注员</label></div>`;
    }
    const rowMarker = (row) => annotator()?.row === Number(row) ? '<span class="live-here" title="标注员正在标注这一条">✎ 标注中</span>' : '';

    document.addEventListener('click', (event) => {
      const target = event.target.closest?.('[data-live-action]');
      if (!target) return;
      const action = target.dataset.liveAction;
      if (action === 'panel') { renderPanel(); panel.togglePopover(); const box = chip.getBoundingClientRect(); panel.style.left = `${Math.max(8, Math.min(innerWidth - panel.offsetWidth - 8, box.left))}px`; panel.style.top = `${box.bottom + 8}px`; }
      if (action === 'close') panel.hidePopover();
      if (action === 'goto') { const row = Number(target.dataset.liveRow); if (app.taskRows().includes(row)) { if (panel.matches(':popover-open')) panel.hidePopover(); app.openRow(row); } }
    });
    document.addEventListener('change', (event) => {
      if (event.target.id === 'live-follow') { follow = event.target.checked; followedRow = null; renderChip(); app.toast(follow ? '已开启跟随：标注员切换条目时，你的编辑区同步切换。' : '已关闭跟随。'); }
      if (event.target.id === 'live-share') {
        sharing = event.target.checked; store.set(SHARE_KEY, sharing ? 'on' : 'off');
        if (sharing) { lastSid = null; flush(); presence(); } else if (sid()) send('leave', { sid:sid() });
        renderChip(); app.toast(sharing ? '已开启实时共享。' : '已关闭实时共享，质检员将看不到你的进度。');
      }
      if (event.target.id === 'live-name') {
        const value = event.target.value.trim(); if (!value) return;
        name = value; store.set(NAME_KEY, name);
        const avatar = $('.topbar .avatar'); if (avatar) { avatar.textContent = name.slice(0, 1); avatar.nextElementSibling.textContent = `标注员 · ${name}`; }
        presence(); renderChip();
      }
    });
    addEventListener('pagehide', () => { if (sid() && sharing) send('leave', { sid:sid() }); });

    // -------- 消息
    listeners.add((message) => {
      if (message.t === 'discover') { if (role === 'annotator') presence(); return; }
      const mine = sid();
      if (!mine || message.sid !== mine) return;
      if (message.t === 'presence') onPeer(message);
      else if (message.t === 'leave') { peers.delete(message.from); renderChip(); decorateEditor(); }
      else if (message.t === 'need-snapshot') { if (role === 'annotator') sendSnapshot(message.from); }
      else if (message.t === 'snapshot') { if (role === 'qc' && loaded === false) loadSnapshot(message); }
      else if (message.t === 'ops') { if (loaded === true) apply(message); else queued.push(message); }
      else if (message.t === 'qc-records') { if (role === 'annotator') receiveRecords(message); }
    });

    let sessionSeen = null;
    function tick() {
      const current = sid();
      if (current !== sessionSeen) { sessionSeen = current; peers.clear(); if (current) { restoreSessionData(); if (role === 'annotator') { lastSid = null; flush(); } } }
      if (role === 'qc' && loaded === false) { send('need-snapshot', { sid:liveSid }); renderWaiting('正在连接标注员的实时会话…'); }
      presence(); renderChip();
    }
    connect().then(() => { tick(); setInterval(tick, HEARTBEAT); });
    renderChip();

    return window.FramewordsLive.current = {
      role, isLive:true, changed, moved:() => { presence(); renderChip(); }, decorateEditor, bannerMarkup, rowMarker, publishRecords, editedByQc,
      republish:() => { if (lastRecords) publishRecords(lastRecords, qcProgress); },
      waiting:() => loaded !== true, annotator, sessionId:sid,
    };
  }

  window.FramewordsLive = { attach, discover, connect, clientId, current:null };
})();
