/* 剪迹 · 可拖拽停靠的工作台布局（视频、文生图、文本三个工作台共用，质检模式同样适用）
 * 工作台拆成五个面板：任务导航、详情与工具、媒体 / 对话区、时间轴 / 缩略图、编辑区。
 * - 拖动面板顶部的抓手，放到另一个面板的左 / 右（新的一列）、上 / 下（同一列上下排）或中间（互换位置）；
 * - 列与列、上下面板之间的分隔条可以拖动调整宽度和高度；
 * - 布局按工作台分别保存在本机浏览器，可一键恢复默认或套用预设。
 * 布局数据：{ cols:[{ w:列宽(px，含媒体区的列自适应), panels:[{ id, grow }] }] }
 */
(() => {
  'use strict';
  function createLayout(ws, kind, customPanels) {
    const KEY = `framewords-dock-v1-${kind}`, LOCK_KEY = 'framewords-dock-locked';
    const PANELS = customPanels || {
      tasks:{ selector:'.task-nav', name:'任务导航', width:170 },
      details:{ selector:'.details-panel', name:'详情与工具', width:170 },
      media:{ selector:'.media-panel', name:kind === 'text' ? '对话区' : kind === 't2i' ? '图片区' : '视频区' },
      timeline:{ selector:'.timeline-panel', name:kind === 'video' ? '时间轴' : '缩略图', width:320 },
      editor:{ selector:'.editor-panel', name:'编辑区', width:420 },
    };
    const nodes = {};
    for (const [id, panel] of Object.entries(PANELS)) { const node = ws.querySelector(`:scope > ${panel.selector}`); if (node) nodes[id] = node; }
    const has = (id) => !!nodes[id];
    const extras = [...ws.children].filter((child) => !Object.values(nodes).includes(child)); // 原有的分隔条等，停靠模式下隐藏
    const editorWidth = () => parseInt(getComputedStyle(document.documentElement).getPropertyValue('--editor-width')) || (kind === 'text' ? 440 : 410);

    const P = (id, grow = 1) => has(id) ? [{ id, grow }] : [];
    const mediaStack = () => [...P('media', 3), ...P('timeline', 1.1)];
    const PRESETS = {
      default:{ name:'默认', note:'导航 · 工具 · 媒体 · 编辑', cols:() => [{ w:170, panels:P('tasks') }, { w:170, panels:P('details') }, { panels:mediaStack() }, { w:editorWidth(), panels:P('editor') }] },
      editorLeft:{ name:'编辑区在左', note:'导航 · 编辑 · 媒体 · 工具', cols:() => [{ w:170, panels:P('tasks') }, { w:editorWidth(), panels:P('editor') }, { panels:mediaStack() }, { w:170, panels:P('details') }] },
      toolsRight:{ name:'工具在右', note:'导航 · 媒体 · 工具 · 编辑', cols:() => [{ w:170, panels:P('tasks') }, { panels:mediaStack() }, { w:170, panels:P('details') }, { w:editorWidth(), panels:P('editor') }] },
      compact:{ name:'导航与工具合并', note:'导航和工具上下排，媒体更宽', cols:() => [{ w:190, panels:[...P('tasks', 1), ...P('details', 1.6)] }, { panels:mediaStack() }, { w:editorWidth(), panels:P('editor') }] },
    };

    let layout = load() || preset(customPanels ? 'compact' : 'default');
    let locked = localStorage.getItem(LOCK_KEY) === '1';
    function preset(name) { return { cols:PRESETS[name].cols().filter((col) => col.panels.length) }; }
    function load() {
      try {
        const saved = JSON.parse(localStorage.getItem(KEY) || 'null');
        if (!saved?.cols?.length) return null;
        const seen = saved.cols.flatMap((col) => col.panels.map((panel) => panel.id));
        const wanted = Object.keys(nodes);
        // 保存的布局和当前页面的面板对不上（例如版本变化）时放弃
        if (seen.length !== wanted.length || !wanted.every((id) => seen.includes(id))) return null;
        return saved;
      } catch { return null; }
    }
    function save() { try { localStorage.setItem(KEY, JSON.stringify(layout)); } catch { /* 存不下就只在本次生效 */ } }

    // ---------------------------------------------------------------- 渲染
    const flexible = (col) => col.panels.some((panel) => panel.id === 'media');
    function render() {
      const playing = [...ws.querySelectorAll('video')].filter((video) => !video.paused);
      ws.classList.add('docked');
      const fragment = document.createDocumentFragment();
      layout.cols.forEach((col, ci) => {
        if (ci) fragment.append(gutter('x', ci));
        const column = document.createElement('div');
        column.className = 'dock-col'; column.dataset.col = ci;
        col.panels.forEach((panel, pi) => {
          if (pi) column.append(gutter('y', ci, pi));
          const node = nodes[panel.id];
          node.classList.add('dock-panel'); node.dataset.dock = panel.id;
          node.style.flex = `${panel.grow} 1 0px`;
          grip(node, panel.id);
          column.append(node);
        });
        fragment.append(column);
      });
      extras.forEach((node) => fragment.append(node));
      ws.replaceChildren(fragment);
      playing.forEach((video) => video.play().catch(() => {}));
      sizes();
      requestAnimationFrame(() => window.dispatchEvent(new Event('resize')));
    }
    // 列宽、折叠与隐藏：不移动节点，只改样式（避免打断播放）
    function sizes() {
      const columns = [...ws.querySelectorAll(':scope > .dock-col')];
      columns.forEach((column, ci) => {
        const col = layout.cols[ci];
        col.panels.forEach((panel) => nodes[panel.id].classList.toggle('dock-hidden', hidden(panel.id)));
        const visible = col.panels.filter((panel) => !hidden(panel.id));
        column.hidden = !visible.length;
        const collapsedNav = ws.classList.contains('collapsed') && col.panels.length === 1 && col.panels[0].id === 'tasks';
        column.style.flex = flexible(col) ? '1 1 0px' : `0 0 ${collapsedNav ? 44 : col.w || 300}px`;
        // 同一列里被隐藏的面板旁边的分隔条一起隐藏
        [...column.querySelectorAll(':scope > .dock-gutter')].forEach((bar) => { const pi = Number(bar.dataset.index); bar.hidden = hidden(col.panels[pi - 1].id) || hidden(col.panels[pi].id); });
      });
      // 列之间的分隔条：左右两侧都有可见列时才显示
      ws.querySelectorAll(':scope > .dock-gutter').forEach((bar) => {
        const ci = Number(bar.dataset.index);
        bar.hidden = columns.slice(0, ci).every((column) => column.hidden) || columns.slice(ci).every((column) => column.hidden) || columns[ci].hidden;
      });
      ws.classList.toggle('dock-locked', locked);
    }
    // 详情与工具可单独隐藏；专注模式（focus.js）隐藏导航与工具，文生图另隐藏缩略图栏
    const hidden = (id) => (id === 'details' && ws.classList.contains('details-hidden')) || (ws.classList.contains('focus') && (id === 'tasks' || id === 'details' || (id === 'timeline' && kind === 't2i')));
    const observer = new MutationObserver(sizes);
    observer.observe(ws, { attributes:true, attributeFilter:['class'] });

    // ---------------------------------------------------------------- 分隔条：调整列宽、上下高度
    function gutter(axis, ci, pi) {
      const bar = document.createElement('div');
      bar.className = `dock-gutter ${axis}`; bar.dataset.index = axis === 'x' ? ci : pi;
      bar.setAttribute('role', 'separator'); bar.setAttribute('aria-orientation', axis === 'x' ? 'vertical' : 'horizontal');
      bar.title = axis === 'x' ? '拖动调整宽度' : '拖动调整高度';
      bar.addEventListener('pointerdown', (event) => {
        if (locked) return;
        event.preventDefault();
        bar.setPointerCapture(event.pointerId); bar.classList.add('active');
        const start = { x:event.clientX, y:event.clientY };
        let move;
        if (axis === 'x') {
          const columns = [...ws.querySelectorAll(':scope > .dock-col')];
          // 调整离分隔条最近、宽度固定的那一列
          const left = [...layout.cols.keys()].slice(0, ci).reverse().find((index) => !columns[index].hidden);
          const right = [...layout.cols.keys()].slice(ci).find((index) => !columns[index].hidden);
          const target = left !== undefined && !flexible(layout.cols[left]) ? { index:left, sign:1 } : right !== undefined && !flexible(layout.cols[right]) ? { index:right, sign:-1 } : null;
          if (!target) return;
          const width = columns[target.index].getBoundingClientRect().width;
          move = (pointer) => { layout.cols[target.index].w = Math.round(Math.max(120, Math.min(900, width + target.sign * (pointer.clientX - start.x)))); sizes(); };
        } else {
          const col = layout.cols[ci];
          const items = [...ws.querySelectorAll(`:scope > .dock-col[data-col="${ci}"] > .dock-panel`)];
          const a = items[pi - 1].getBoundingClientRect().height, b = items[pi].getBoundingClientRect().height;
          move = (pointer) => {
            const delta = Math.max(80 - a, Math.min(b - 80, pointer.clientY - start.y));
            col.panels[pi - 1].grow = a + delta; col.panels[pi].grow = b - delta;
            items[pi - 1].style.flex = `${col.panels[pi - 1].grow} 1 0px`; items[pi].style.flex = `${col.panels[pi].grow} 1 0px`;
          };
        }
        bar.addEventListener('pointermove', move);
        bar.addEventListener('lostpointercapture', () => { bar.removeEventListener('pointermove', move); bar.classList.remove('active'); save(); window.dispatchEvent(new Event('resize')); }, { once:true });
      });
      return bar;
    }

    // ---------------------------------------------------------------- 拖动面板
    function grip(node, id) {
      if (node.querySelector(':scope > .dock-grip')) return;
      const handle = document.createElement('button');
      handle.type = 'button'; handle.className = 'dock-grip';
      handle.title = `按住拖动“${PANELS[id].name}”，放到其他面板的左右、上下或中间`;
      handle.setAttribute('aria-label', `移动${PANELS[id].name}`);
      handle.innerHTML = `<i aria-hidden="true">⠿</i><span>${PANELS[id].name}</span>`;
      handle.addEventListener('pointerdown', (event) => { if (!locked && event.button === 0) startDrag(id, event); });
      node.prepend(handle);
    }
    function startDrag(id, event) {
      event.preventDefault();
      const source = nodes[id];
      const ghost = document.createElement('div'); ghost.className = 'dock-ghost'; ghost.textContent = PANELS[id].name;
      const hint = document.createElement('div'); hint.className = 'dock-hint'; hint.hidden = true;
      document.body.append(ghost, hint);
      document.body.classList.add('dock-dragging'); source.classList.add('dock-source');
      let drop = null;
      const move = (pointer) => {
        ghost.style.left = `${pointer.clientX + 14}px`; ghost.style.top = `${pointer.clientY + 12}px`;
        drop = target(pointer.clientX, pointer.clientY, id);
        if (!drop) { hint.hidden = true; return; }
        const r = drop.rect;
        Object.assign(hint.style, { left:`${r.left}px`, top:`${r.top}px`, width:`${r.width}px`, height:`${r.height}px` });
        hint.dataset.label = drop.label; hint.hidden = false;
      };
      const end = (cancel) => {
        document.removeEventListener('pointermove', move); document.removeEventListener('pointerup', up); document.removeEventListener('keydown', key);
        ghost.remove(); hint.remove();
        document.body.classList.remove('dock-dragging'); source.classList.remove('dock-source');
        if (!cancel && drop) { place(id, drop); save(); render(); }
      };
      const up = () => end(false);
      const key = (keyEvent) => { if (keyEvent.key === 'Escape') end(true); };
      document.addEventListener('pointermove', move); document.addEventListener('pointerup', up); document.addEventListener('keydown', key);
      move(event);
    }
    // 根据指针位置算出放置方式：面板左右 25% 新建一列，上下 30% 同列上下排，中间互换
    function target(x, y, id) {
      const panel = document.elementFromPoint(x, y)?.closest?.('.dock-panel');
      if (!panel || !ws.contains(panel) || panel.dataset.dock === id) return null;
      const r = panel.getBoundingClientRect(); const column = panel.parentElement.getBoundingClientRect();
      const name = PANELS[panel.dataset.dock].name;
      const fx = (x - r.left) / r.width, fy = (y - r.top) / r.height;
      if (fx < 0.25) return { to:panel.dataset.dock, zone:'left', label:`放在“${name}”左侧（新的一列）`, rect:{ left:column.left, top:column.top, width:Math.min(column.width * 0.4, 180), height:column.height } };
      if (fx > 0.75) { const width = Math.min(column.width * 0.4, 180); return { to:panel.dataset.dock, zone:'right', label:`放在“${name}”右侧（新的一列）`, rect:{ left:column.right - width, top:column.top, width, height:column.height } }; }
      if (fy < 0.3) return { to:panel.dataset.dock, zone:'top', label:`放在“${name}”上方`, rect:{ left:r.left, top:r.top, width:r.width, height:r.height / 2 } };
      if (fy > 0.7) return { to:panel.dataset.dock, zone:'bottom', label:`放在“${name}”下方`, rect:{ left:r.left, top:r.top + r.height / 2, width:r.width, height:r.height / 2 } };
      return { to:panel.dataset.dock, zone:'center', label:`与“${name}”互换位置`, rect:{ left:r.left, top:r.top, width:r.width, height:r.height } };
    }
    const locate = (id) => { for (const [ci, col] of layout.cols.entries()) { const pi = col.panels.findIndex((panel) => panel.id === id); if (pi >= 0) return { ci, pi }; } return null; };
    function place(id, drop) {
      const from = locate(id), to = locate(drop.to);
      if (!from || !to) return;
      if (drop.zone === 'center') {
        const a = layout.cols[from.ci].panels[from.pi], b = layout.cols[to.ci].panels[to.pi];
        layout.cols[from.ci].panels[from.pi] = { ...b, grow:a.grow }; layout.cols[to.ci].panels[to.pi] = { ...a, grow:b.grow };
        // 单个面板的列换成别的面板时，宽度改用新面板的默认宽度
        for (const ci of [from.ci, to.ci]) { const col = layout.cols[ci]; if (col.panels.length === 1 && !flexible(col)) col.w = col.panels[0].id === 'editor' ? editorWidth() : PANELS[col.panels[0].id].width || 300; }
      } else {
      const [moved] = layout.cols[from.ci].panels.splice(from.pi, 1);
      const targetCol = layout.cols[to.ci];
      if (drop.zone === 'top' || drop.zone === 'bottom') {
        const index = targetCol.panels.findIndex((panel) => panel.id === drop.to);
        moved.grow = targetCol.panels[index].grow;
        targetCol.panels.splice(drop.zone === 'top' ? index : index + 1, 0, moved);
        if (!targetCol.w && !flexible(targetCol)) targetCol.w = PANELS[moved.id].width || 300;
      } else {
        const ci = layout.cols.indexOf(targetCol);
        layout.cols.splice(drop.zone === 'left' ? ci : ci + 1, 0, { w:moved.id === 'editor' ? editorWidth() : PANELS[moved.id].width || 300, panels:[{ ...moved, grow:1 }] });
      }
      }
      layout.cols = layout.cols.filter((col) => col.panels.length);
      // 拆出媒体区之后，原来那一列需要一个固定宽度
      layout.cols.forEach((col) => { if (!flexible(col) && !col.w) col.w = Math.max(...col.panels.map((panel) => PANELS[panel.id].width || 300)); });
    }

    // ---------------------------------------------------------------- 对外：预设、恢复、锁定（界面设置面板调用）
    const api = {
      dispose() { observer.disconnect(); },
      presets:Object.entries(PRESETS).map(([key, item]) => ({ key, name:item.name, note:item.note })),
      apply(name) { layout = preset(name); save(); render(); },
      reset() { localStorage.removeItem(KEY); layout = preset('default'); render(); },
      locked:() => locked,
      setLocked(value) { locked = !!value; localStorage.setItem(LOCK_KEY, locked ? '1' : '0'); sizes(); },
      kindName:{ video:'视频', t2i:'文生图', text:'文本' }[kind],
    };
    render();
    return api;
  }
  window.createPanelLayout = createLayout;
  const workspace = document.getElementById('workspace');
  if (workspace) {
    const kind = document.body.classList.contains('text') ? 'text' : document.body.classList.contains('t2i') ? 't2i' : 'video';
    window.FramewordsLayout = createLayout(workspace, kind);
  }
})();
