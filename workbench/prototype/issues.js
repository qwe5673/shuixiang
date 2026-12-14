/* 剪迹 · 问题定位弹窗（视频、文生图工作台共用）
 * 操作被规则拦住时（标签在用不能删、未保存不能导出、映射冲突等），不只弹一句提示，
 * 而是列出每一处问题：点“定位”直接跳到对应条目或控件；能自动处理的给出一键处理按钮。
 * FramewordsIssues.show({ title, intro, items:[{ title, detail, badge, locate, locateText }], fixes:[{ text, run, primary, danger }] })
 */
(() => {
  'use strict';
  const MAX_ITEMS = 120;
  const esc = (value) => String(value ?? '').replace(/[&<>"']/g, (char) => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[char]));
  let dialog = null, current = null;

  function ensure() {
    if (dialog) return dialog;
    dialog = document.createElement('dialog');
    dialog.id = 'issue-dialog';
    dialog.setAttribute('aria-labelledby', 'issue-dialog-title');
    document.body.append(dialog);
    dialog.addEventListener('click', (event) => {
      if (event.target === dialog) { dialog.close(); return; } // 点遮罩关闭
      const button = event.target.closest('button');
      if (!button || !current) return;
      if (button.dataset.issueClose !== undefined) { dialog.close(); return; }
      const item = button.dataset.issueLocate !== undefined ? current.items[Number(button.dataset.issueLocate)] : null;
      const fix = button.dataset.issueFix !== undefined ? current.fixes[Number(button.dataset.issueFix)] : null;
      const run = item?.locate || fix?.run;
      if (!run) return;
      dialog.close();
      setTimeout(run, 0);
    });
    return dialog;
  }

  function show(options) {
    const box = ensure();
    current = { items:options.items || [], fixes:options.fixes || [] };
    const items = current.items.slice(0, MAX_ITEMS);
    const fixes = current.fixes;
    box.innerHTML = `<div class="issue-head"><span class="issue-icon" aria-hidden="true">!</span><div><h2 id="issue-dialog-title">${esc(options.title)}</h2>${options.intro ? `<p>${esc(options.intro)}</p>` : ''}</div><button type="button" class="issue-x" data-issue-close aria-label="关闭">×</button></div>
      ${items.length ? `<ol class="issue-list">${items.map((item, index) => `<li><div><strong>${esc(item.title)}</strong>${item.badge ? `<em>${esc(item.badge)}</em>` : ''}${item.detail ? `<span>${esc(item.detail)}</span>` : ''}</div>${item.locate ? `<button type="button" data-issue-locate="${index}">${esc(item.locateText || '定位')} →</button>` : ''}</li>`).join('')}</ol>${current.items.length > MAX_ITEMS ? `<p class="issue-more">还有 ${current.items.length - MAX_ITEMS} 处未列出，处理完上面的再看。</p>` : ''}` : ''}
      <div class="issue-actions">${fixes.map((fix, index) => `<button type="button" class="${fix.primary ? 'primary' : ''}${fix.danger ? ' danger' : ''}" data-issue-fix="${index}">${esc(fix.text)}</button>`).join('')}<button type="button" data-issue-close>${fixes.length ? '取消' : '知道了'}</button></div>`;
    if (box.open) box.close();
    box.showModal();
    (box.querySelector('[data-issue-fix].primary') || box.querySelector('[data-issue-locate]') || box.querySelector('[data-issue-close]'))?.focus();
  }

  // 让某个控件闪烁提示（定位到映射页的某一列、某个输入框等）
  function flash(element) {
    if (!element) return;
    element.scrollIntoView({ block:'center', inline:'center' });
    element.classList.remove('issue-flash'); void element.offsetWidth; element.classList.add('issue-flash');
    element.focus?.({ preventScroll:true });
    setTimeout(() => element.classList.remove('issue-flash'), 2600);
  }

  window.FramewordsIssues = { show, flash };
})();
