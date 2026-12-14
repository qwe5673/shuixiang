(() => {
  'use strict';

  // 顶栏模块切换菜单定位
  const switcherBtn = document.querySelector('[popovertarget="app-switcher"]');
  const switcherMenu = document.getElementById('app-switcher');
  if (switcherBtn && switcherMenu) {
    switcherMenu.addEventListener('beforetoggle', (event) => {
      if (event.newState !== 'open') return;
      const rect = switcherBtn.getBoundingClientRect();
      switcherMenu.style.left = `${Math.max(8, Math.min(innerWidth - 240, rect.left))}px`;
      switcherMenu.style.top = `${rect.bottom + 6}px`;
    });
  }

  const inspector = document.getElementById('inspector');
  const scroller = document.getElementById('insp-body');
  const stage = document.querySelector('.wb-stage');
  if (!inspector || !scroller || !stage) return;

  const textMode = document.body.classList.contains('text');
  const kind = textMode ? 'text' : document.getElementById('video') ? 'video' : 't2i';
  const key = 'jianji-layout:' + location.pathname;
  let prefs = {};
  try { prefs = JSON.parse(localStorage.getItem(key)) || {}; } catch {}

  const handle = inspector.querySelector('.insp-head');
  function apply() {
    document.body.dataset.inspector = prefs.side === 'left' ? 'left' : 'right';
    handle.draggable = !prefs.locked;
    handle.title = prefs.locked ? '' : '按住顶栏拖向左侧画面区可交换左右位置';
    document.getElementById('wb-split').inert = !!prefs.locked;
    try { localStorage.setItem(key, JSON.stringify(prefs)); } catch {}
  }

  const body = document.getElementById('wb-body');
  let docking = null;
  const placements = [];
  function mountDock() {
    if (docking) return;
    const specs = {};
    function panel(id, name, children, width) {
      const element = document.createElement('section');
      element.className = 'panel-' + id;
      for (const child of children.filter(Boolean)) {
        const marker = document.createComment(id);
        child.before(marker);
        placements.push({ child, marker });
        element.append(child);
      }
      body.append(element);
      specs[id] = { selector: '.' + element.className, name, width };
    }
    panel('timeline', textMode ? '阅读工具' : '时间轴 / 缩略图', [stage.querySelector(textMode ? '.chat-controls' : '.mini-timeline')], 260);
    panel('tasks', textMode ? '对话轮次' : '标注条目', [document.getElementById('record-strip')], 180);
    panel('details', '词条与辅助', [inspector.querySelector('.term-rail'), inspector.querySelector('.insp-tools')], 180);
    panel('media', textMode ? '对话原文' : '素材舞台', [stage], 350);
    panel('editor', '检查器', [inspector], 380);
    body.classList.add('workspace', 'free-layout');
    docking = window.createPanelLayout(body, kind, specs);
    docking.setLocked(!!prefs.locked);
    handle.draggable = false;
  }

  function leaveDock() {
    if (!docking) return;
    docking.dispose();
    docking = null;
    for (const { child, marker } of placements.splice(0).reverse()) marker.replaceWith(child);
    body.querySelectorAll(':scope > .dock-col, :scope > .dock-gutter').forEach((node) => node.remove());
    body.prepend(stage, document.getElementById('wb-split'), inspector);
    body.classList.remove('workspace', 'free-layout', 'docked', 'dock-locked');
  }

  window.FramewordsLayout = {
    kindName: { text: '文本', video: '视频', t2i: '文生图' }[kind],
    tip: '标准双栏支持交换左右位置；开启自由排版可任意停靠五个子面板。',
    presets: [
      { key: 'right', name: '编辑区在右', note: '左画面 · 右表单（默认）' },
      { key: 'left', name: '编辑区在左', note: '左表单 · 右画面' },
      { key: 'free', name: '自由停靠', note: '五面板独立拖拽拼装' },
    ],
    apply(side) {
      if (side === 'free') { prefs.free = true; apply(); mountDock(); }
      else { leaveDock(); prefs.free = false; prefs.side = side; apply(); }
    },
    reset() { leaveDock(); prefs = {}; apply(); document.getElementById('wb-body').style.removeProperty('--inspector-width'); },
    locked: () => !!prefs.locked,
    setLocked(value) { prefs.locked = value; apply(); docking?.setLocked(value); },
  };

  let dragging = false;
  handle.addEventListener('dragstart', (event) => {
    if (event.target.closest('button, select, input')) { event.preventDefault(); return; }
    dragging = true;
    event.dataTransfer.effectAllowed = 'move';
    event.dataTransfer.setData('text/plain', '编辑区');
  });
  handle.addEventListener('dragend', () => { dragging = false; });
  stage.addEventListener('dragover', (event) => { if (dragging) event.preventDefault(); });
  stage.addEventListener('drop', (event) => {
    if (!dragging) return;
    event.preventDefault();
    prefs.side = document.body.dataset.inspector === 'left' ? 'right' : 'left';
    apply();
  });
  apply();
  if (prefs.free) mountDock();

  // 专注标注按钮
  const wbHead = document.querySelector('.wb-head');
  if (wbHead) {
    const focus = document.createElement('button');
    focus.type = 'button';
    focus.className = 'tiny ghost';
    focus.title = '切换专注标注（快捷键 F）：隐藏外围次要工具栏';
    const anchor = document.getElementById('guide-button') || document.getElementById('wb-preview-btn');
    if (anchor) anchor.before(focus);
    else wbHead.append(focus);

    function focusMode(on) {
      document.body.classList.toggle('quiet-editor', on);
      focus.textContent = on ? '退出专注' : '专注';
      focus.setAttribute('aria-pressed', String(on));
      try { localStorage.setItem(key + ':quiet', String(on)); } catch {}
    }
    function toggleQuiet() { focusMode(!document.body.classList.contains('quiet-editor')); }
    focusMode(localStorage.getItem(key + ':quiet') === 'true');
    focus.addEventListener('click', toggleQuiet);
    document.addEventListener('keydown', (event) => {
      if (event.key.toLowerCase() !== 'f' || event.repeat || event.altKey || event.ctrlKey || event.metaKey) return;
      if (!document.body.classList.contains('work-mode') || event.target.closest('textarea, input, select, [contenteditable]') || document.querySelector('dialog[open]')) return;
      event.preventDefault();
      toggleQuiet();
    });
  }

  // 标签面板与参考抽屉均作为右侧检查器内嵌浮层打开：
  // 1) 绝不遮挡左侧视频/图片/对话舞台；
  // 2) 绝不重置 #insp-body 滚动条位置，关闭后光标与视野仍在原处。
  const tags = document.getElementById('tag-system-menu');
  if (tags) {
    tags.removeAttribute('popover');
    tags.hidden = true;
    inspector.append(tags);
  }
  const drawer = document.getElementById('drawer');
  if (drawer) {
    inspector.append(drawer);
    new MutationObserver(() => {
      if (!drawer.hidden && tags) tags.hidden = true;
    }).observe(drawer, { attributes: true, attributeFilter: ['hidden'] });
  }
  if (tags && drawer) {
    new MutationObserver(() => {
      if (!tags.hidden) drawer.hidden = true;
    }).observe(tags, { attributes: true, attributeFilter: ['hidden'] });
  }

  // 点击检查器外部或按 Esc 键顺手收起浮层
  document.addEventListener('pointerdown', (event) => {
    const inMenu = event.target.closest('#tag-system-menu, #drawer, [data-action="tags"], [data-action="rules"], [data-action="index"], [data-action="source"], [data-action="validate"], dialog');
    if (inMenu) return;
    if (tags && !tags.hidden) tags.hidden = true;
    if (drawer && !drawer.hidden) drawer.hidden = true;
  });
  document.addEventListener('keydown', (event) => {
    if (event.key === 'Escape' && !document.querySelector('dialog[open]')) {
      if (tags) tags.hidden = true;
      if (drawer) drawer.hidden = true;
    }
  });
})();
