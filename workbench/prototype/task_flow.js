// 共用的待办导航。只检查当前工作表，不改变完成状态。
(() => {
  'use strict';
  function queue(state, taskRows, rowKey, groupKey) {
    const flags = () => window.FramewordsIO.readFlags(state.workbook.hash);
    const pending = (row, marked) => !state.completed[rowKey(row)] && !marked[rowKey(row)];
    function first(rows = taskRows()) {
      const marked = flags();
      return rows.find(row => pending(row, marked)) ?? rows.find(row => marked[rowKey(row)]) ?? rows[0];
    }
    function next() {
      const marked = flags();
      const current = state.row;
      const rows = taskRows();
      // 只分组一次，避免针对每个视频或提示词重复遍历整张表。
      const groups = new Map();
      for (const row of rows) {
        const key = groupKey ? groupKey(row) : row;
        if (!groups.has(key)) groups.set(key, []);
        groups.get(key).push(row);
      }
      const key = groupKey ? groupKey(current) : current;
      const order = [...groups.keys()];
      const offset = order.indexOf(key);
      for (let i = 0; i < order.length; i++) {
        const group = groups.get(order[(Math.max(0,offset) + i) % order.length]);
        group.sort((a,b) => a-b);
        const index = group.indexOf(current);
        for (let j = 1; j <= group.length; j++) {
          const row = group[(index+j) % group.length];
          if (row !== current && pending(row, marked)) return row;
        }
      }
    }
    function hasFlags() {
      const marked = flags();
      return taskRows().some(row => marked[rowKey(row)]);
    }
    function resolve() {
      if (state.completed[rowKey()] && flags()[rowKey()]) window.FramewordsIO.toggleFlag(state.workbook.hash, rowKey());
    }
    return { first, next, hasFlags, resolve };
  }

  function bind(isReview, jump) {
    if (isReview) {
      const draft = document.querySelector('[data-action="save-record"], [data-action="save-turn"]');
      if (draft) draft.textContent = '仅保存质检草稿 (Ctrl+S)';
    }
    const button = document.createElement('button');
    button.type = 'button';
    button.id = 'jump-pending';
    button.className = 'tiny';
    button.textContent = isReview ? '下一待审' : '下一待标';
    button.title = isReview ? '保留草稿，跳到下一条未判定的抽检任务（Alt+N）' : '保留草稿，跳过已保存和存疑的任务（Alt+N）';
    button.setAttribute('aria-keyshortcuts', 'Alt+N');
    button.addEventListener('click', jump);
    document.getElementById('rules-button').before(button);
    document.addEventListener('keydown', event => {
      if (event.isComposing || event.defaultPrevented || !event.altKey || event.ctrlKey || event.metaKey || event.shiftKey ||
          event.code !== 'KeyN' || !document.body.classList.contains('work-mode') ||
          document.querySelector('dialog[open], .popup:popover-open, #drawer:not([hidden]), #tag-system-menu:not([hidden])')) return;
      event.preventDefault();
      if (!event.repeat) button.click();
    });
  }

  function locate(target) {
    if (!target) return;
    target.scrollIntoView({block:'nearest'});
    target.focus({preventScroll:true});
  }
  const saveKeys = /Mac|iPhone|iPad/.test(navigator.platform) ? '⌘ ↵' : 'Ctrl ↵';
  document.querySelectorAll('#save-next-btn kbd').forEach(el => { el.textContent = saveKeys; });
  window.FramewordsFlow = {queue, bind, locate, saveKeys};
})();
