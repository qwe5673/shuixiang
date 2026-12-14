/* 剪迹 · 界面主题与布局设置（所有页面共用）
 * 三套主题：明亮极简（light）、专业深色（dark）、柔和护眼（green）。支持自定义品牌强调色与面板排版预设。
 */
(() => {
  'use strict';
  const THEME_KEY = 'framewords-portfolio-theme';
  const THEMES = {
    light: { name: '明亮', note: '清爽中性灰白', accent: '#2563eb', preview: ['#f6f7f9', '#ffffff', '#111827', '#e5e7eb'] },
    dark: { name: '深色', note: '审片低眩光', accent: '#5b8def', preview: ['#0d0f14', '#151821', '#f3f4f6', '#252a37'] },
    green: { name: '护眼', note: '长时间标注', accent: '#247550', preview: ['#e9f0e8', '#f6faf5', '#16261c', '#cfe0ce'] },
  };
  const SWATCHES = ['#2563eb', '#4f46e5', '#0d9488', '#247550', '#475569', '#d97706', '#e11d48', '#7c3aed'];
  const store = {
    get: (key) => { try { return localStorage.getItem(key); } catch { return null; } },
    set: (key, value) => { try { localStorage.setItem(key, value); } catch { /* 忽略 */ } },
    remove: (key) => { try { localStorage.removeItem(key); } catch { /* 忽略 */ } },
  };
  const root = document.documentElement;
  const accentKey = (theme) => `framewords-portfolio-accent-${theme}`;
  const currentTheme = () => THEMES[store.get(THEME_KEY)] ? store.get(THEME_KEY) : 'light';
  const accentOf = (theme) => store.get(accentKey(theme)) || THEMES[theme].accent;

  function apply() {
    const theme = currentTheme();
    root.dataset.theme = theme;
    const custom = store.get(accentKey(theme));
    if (custom) root.style.setProperty('--accent', custom);
    else root.style.removeProperty('--accent');
  }
  apply();

  addEventListener('storage', (event) => {
    if (event.key === THEME_KEY || String(event.key).startsWith('framewords-portfolio-accent-')) {
      apply();
      if (panel?.matches(':popover-open')) renderPanel();
    }
  });

  let panel = null, trigger = null;
  const esc = (value) => String(value ?? '').replace(/[&<>"']/g, (char) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[char]));

  function renderPanel() {
    const theme = currentTheme();
    const accent = accentOf(theme);
    const layout = window.FramewordsLayout;
    panel.innerHTML = `<div class="ui-panel-head"><strong>界面偏好</strong><button type="button" data-ui="close">完成</button></div>
      <section class="ui-section"><h4>外观模式</h4><div class="theme-cards">${Object.entries(THEMES).map(([key, item]) => `<button type="button" class="theme-card ${key === theme ? 'on' : ''}" data-ui-theme="${key}" aria-pressed="${key === theme}"><span class="pv" style="background:${item.preview[0]}"><i style="background:${item.preview[1]};border-color:${item.preview[3]}"></i><i style="background:${item.preview[1]};border-color:${item.preview[3]}"><b style="background:${accentOf(key)}"></b><b style="background:${item.preview[2]};opacity:.45"></b></i></span><strong>${item.name}</strong><small>${item.note}</small></button>`).join('')}</div></section>
      <section class="ui-section"><h4>强调色<small>按钮与高亮状态</small></h4><div class="accent-swatches">${SWATCHES.map((color) => `<button type="button" data-ui-accent="${color}" class="${color.toLowerCase() === accent.toLowerCase() ? 'on' : ''}" style="background:${color}" title="${color}" aria-label="主色 ${color}"></button>`).join('')}<label class="accent-custom" title="自定义颜色"><input type="color" id="ui-accent-input" value="${esc(accent)}"><span>自选</span></label></div><button type="button" class="ui-link" data-ui="accent-reset">恢复默认强调色</button></section>
      ${layout ? `<section class="ui-section"><h4>排版预设<small>${layout.kindName}工作台</small></h4><p class="ui-tip">${layout.tip || '双栏可左右互换，也可拖动分隔线调节画面与表单比例。'}</p><div class="layout-presets">${layout.presets.map((item) => `<button type="button" data-ui-layout="${item.key}"><strong>${item.name}</strong><small>${item.note}</small></button>`).join('')}</div><div class="ui-row"><label class="ui-check"><input type="checkbox" id="ui-lock" ${layout.locked() ? 'checked' : ''}>锁定分隔比例</label><button type="button" class="ui-link" data-ui="layout-reset">恢复默认</button></div></section>` : ''}
      <p class="ui-foot">偏好保存在本地浏览器，所有模块同步生效。</p>`;
  }

  function open() {
    renderPanel();
    panel.togglePopover();
    if (!panel.matches(':popover-open')) return;
    const box = trigger.getBoundingClientRect();
    panel.style.left = `${Math.max(8, Math.min(innerWidth - panel.offsetWidth - 8, box.right - panel.offsetWidth))}px`;
    panel.style.top = `${box.bottom + 6}px`;
  }

  function setup() {
    const topbar = document.querySelector('.topbar');
    if (!topbar || document.getElementById('ui-trigger')) return;
    trigger = document.createElement('button');
    trigger.type = 'button';
    trigger.id = 'ui-trigger';
    trigger.className = 'ui-trigger';
    trigger.innerHTML = '<span aria-hidden="true">◐</span><em>外观</em>';
    trigger.title = '切换亮色 / 深色 / 护眼模式与工作台排版';
    const anchor = topbar.querySelector(':scope > .user-chip') || topbar.querySelector(':scope > .avatar') || topbar.querySelector(':scope > .qc-exit');
    if (anchor) anchor.before(trigger);
    else topbar.append(trigger);

    panel = document.createElement('div');
    panel.id = 'ui-panel';
    panel.setAttribute('popover', '');
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-label', '界面偏好');
    document.body.append(panel);

    trigger.addEventListener('click', open);
    panel.addEventListener('click', (event) => {
      const target = event.target.closest('button');
      if (!target) return;
      const theme = currentTheme();
      if (target.dataset.ui === 'close') { panel.hidePopover(); return; }
      if (target.dataset.uiTheme) { store.set(THEME_KEY, target.dataset.uiTheme); apply(); }
      if (target.dataset.uiAccent) { store.set(accentKey(theme), target.dataset.uiAccent); apply(); }
      if (target.dataset.ui === 'accent-reset') { store.remove(accentKey(theme)); apply(); }
      if (target.dataset.uiLayout) window.FramewordsLayout?.apply(target.dataset.uiLayout);
      if (target.dataset.ui === 'layout-reset') window.FramewordsLayout?.reset();
      renderPanel();
    });
    panel.addEventListener('input', (event) => {
      if (event.target.id === 'ui-accent-input') {
        store.set(accentKey(currentTheme()), event.target.value);
        apply();
      }
    });
    panel.addEventListener('change', (event) => {
      if (event.target.id === 'ui-accent-input') renderPanel();
      if (event.target.id === 'ui-lock') window.FramewordsLayout?.setLocked(event.target.checked);
    });
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', setup);
  else setup();
  window.FramewordsTheme = { apply, themes: THEMES };
})();
