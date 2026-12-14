/* 剪迹 · 回写预览看板与映射页标签体系（视频、文生图工作台共用）
 * 回写预览：与字段映射页同样的布局——左侧工作表页签＋按导出结果呈现的表格（修改标黄、新增标绿、清空置灰），
 * 右侧导出概览、改动清单、下拉选项，底部固定“导出 Excel”。标签体系页签显示导出后的大纲。
 * 映射页：右侧“标签体系”卡片（来源、各级数量、层级预览），标签体系表可按层级查看。
 */
(() => {
  'use strict';
  const MAX_ROWS = 100, MAX_LIST = 80;
  const TAG_TAB = '__tags__';

  function create(ctx) {
    const { state } = ctx;
    const esc = ctx.escapeHtml;
    const X = () => window.FramewordsXlsx;
    const colOf = (address) => address.match(/[A-Z]+/)[0];
    const rowOf = (address) => Number(address.match(/\d+/)[0]);
    const byColumn = (a, b) => X().colNum(a) - X().colNum(b);
    const tagSheet = () => state.workbook.sheets.find((sheet) => sheet.name === state.config.tags);
    const roleOfColumn = (column) => Object.keys(state.config.fields).find((role) => state.config.fields[role] === column) || '';
    // 数据表列对应的字段名（文本标注按轮次区分：“第2轮 审核结果”）
    const columnLabel = (column) => ctx.columnLabel ? ctx.columnLabel(column) : ctx.labels[roleOfColumn(column)] || '';
    let page = 0;
    let selected = null, onlyChanged = false, focus = null, rawTags = false;

    // ---------------------------------------------------------------- 改动汇总
    function sheetChanges(sheet) {
      const cells = new Map(), added = new Set(), removed = new Set();
      const isData = sheet.name === state.config.sheet;
      const label = (column, fallback) => fallback || (isData ? columnLabel(column) : '');
      for (const patch of Object.values(state.patches)) if (patch.path === sheet.path) cells.set(patch.address, { value:patch.value, original:patch.original ?? '', label:patch.label || label(colOf(patch.address)) });
      for (const record of state.addedRows) if (record.path === sheet.path) { added.add(record.row); for (const [column, cell] of Object.entries(record.cells)) cells.set(`${column}${record.row}`, { value:cell.value, original:'', label:label(column) }); }
      for (const record of state.deletedRows) if (record.path === sheet.path) removed.add(record.row);
      for (const change of ctx.termChanges()) if (change.path === sheet.path) { if (change.appended) added.add(change.row); cells.set(change.address, { value:change.value, original:change.appended ? '' : change.original, label:change.label }); }
      return { cells, added, removed };
    }
    const tagInfo = () => ctx.tagSystem && state.config.fields.tags ? ctx.tagSystem.board() : null;
    function tabs() {
      const tag = tagInfo();
      const list = state.workbook.sheets.map((sheet) => {
        if (tag && tag.rows.length && sheet.name === tag.sheetName) return { id:TAG_TAB, name:sheet.name, note:'大纲', count:tag.added + tag.deleted.length };
        return { id:sheet.name, name:sheet.name, note:sheet.name === state.config.sheet ? '数据' : '', count:changeList(sheet).length };
      });
      if (tag && tag.rows.length && tag.isNew) list.push({ id:TAG_TAB, name:'标签体系', note:'新建', count:tag.rows.length });
      return list;
    }
    // 一张表的改动清单：修改的单元格逐格列出，新增行、清空行各算一条。
    function changeList(sheet) {
      const { cells, added, removed } = sheetChanges(sheet);
      const out = [];
      for (const [address, change] of [...cells].filter(([address]) => !added.has(rowOf(address))).sort((a, b) => rowOf(a[0]) - rowOf(b[0]) || byColumn(colOf(a[0]), colOf(b[0])))) out.push({ tab:sheet.name, sheet:sheet.name, address, ...change });
      for (const row of [...added].sort((a, b) => a - b)) {
        const own = [...cells].filter(([address]) => rowOf(address) === row).sort((a, b) => byColumn(colOf(a[0]), colOf(b[0])));
        const summary = own.filter(([, change]) => String(change.value).trim()).slice(0, 4).map(([, change]) => change.label ? `${change.label}：${change.value}` : change.value).join(' · ');
        out.push({ tab:sheet.name, sheet:sheet.name, address:own[0]?.[0] || `A${row}`, label:`新增第${row}行 · 写入 ${own.length} 格`, original:'', value:summary });
      }
      for (const row of removed) out.push({ tab:sheet.name, sheet:sheet.name, address:`A${row}`, label:`清空第${row}行`, original:'原有内容', value:'' });
      return out;
    }
    function allChanges() {
      const out = [];
      for (const sheet of state.workbook.sheets) {
        if (tagInfo()?.rows.length && sheet.name === tagInfo().sheetName) continue;
        out.push(...changeList(sheet));
      }
      const tag = tagInfo();
      if (tag?.rows.length) {
        const name = tag.sheetName || '标签体系（新建）';
        tag.rows.forEach((item, index) => { if (item.custom) out.push({ tab:TAG_TAB, sheet:name, address:`A${index + 2}`, label:`新增${item.depth}级标签`, original:'', value:item.path.join(' / ') }); });
        tag.deleted.forEach((key) => out.push({ tab:TAG_TAB, sheet:name, address:'删除', label:'删除标签', original:key, value:'' }));
      }
      return out;
    }

    // ---------------------------------------------------------------- 表格
    function gridMarkup(sheet) {
      const { cells, added, removed } = sheetChanges(sheet);
      const isData = sheet.name === state.config.sheet;
      const header = isData ? state.config.header : (sheet.rows[0] || 1);
      const columns = [...new Set([...sheet.cells.keys(), ...cells.keys()].map(colOf))].sort(byColumn);
      const changedRows = new Set([...[...cells.keys()].map(rowOf), ...removed, ...added]);
      let rows = [...new Set([...sheet.rows, ...added])].sort((a, b) => a - b);
      if (onlyChanged) rows = rows.filter((row) => row <= header || changedRows.has(row));
      const pages = Math.max(1, Math.ceil(rows.length / MAX_ROWS));
      const located = focus ? rows.indexOf(rowOf(focus)) : -1;
      page = located >= 0 ? Math.floor(located / MAX_ROWS) : Math.min(pages - 1, Math.max(0, page));
      const total = rows.length;
      rows = rows.slice(page * MAX_ROWS, (page + 1) * MAX_ROWS);
      const pager = pages > 1 ? `<nav class="board-pager" aria-label="预览分页"><button data-board-step="-1" ${!page ? 'disabled' : ''}>上一页</button><label>第 <input type="number" min="1" max="${pages}" value="${page+1}" data-board-page aria-label="预览页码"> / ${pages} 页</label><button data-board-step="1" ${page+1 >= pages ? 'disabled' : ''}>下一页</button></nav>` : '';
      if (!columns.length) return '<p class="board-empty">这张工作表是空的，导出时保持不变。</p>';
      const head = columns.map((column) => { const name = isData ? columnLabel(column) : ''; return `<th class="${name ? 'mapped' : ''}">${column}${name ? `<small>${esc(name)}</small>` : ''}</th>`; }).join('');
      const body = rows.map((row) => {
        const kind = removed.has(row) ? 'row-removed' : added.has(row) ? 'row-added' : row === header ? 'row-header' : '';
        const mark = removed.has(row) ? '<em>清空</em>' : added.has(row) ? '<em>新增</em>' : '';
        return `<tr class="${kind}"><th>${row}${mark}</th>${columns.map((column) => {
          const address = `${column}${row}`, change = cells.get(address);
          const value = change ? change.value : sheet.cells.get(address)?.value ?? '';
          const title = change ? `${address}${change.label ? ` · ${change.label}` : ''}\n原：${change.original === '' ? '（空）' : change.original}\n写入：${change.value === '' ? '（清空）' : change.value}` : String(value);
          return `<td data-addr="${address}" class="${change ? 'chg' : ''}${focus === address ? ' flash' : ''}" title="${esc(title)}">${esc(value)}</td>`;
        }).join('')}</tr>`;
      }).join('');
      return `<div class="table-scroll board-scroll"><table class="board-table"><thead><tr><th>行</th>${head}</tr></thead><tbody>${body}</tbody></table>${onlyChanged && total <= 1 ? '<p class="board-empty">这张工作表没有改动。</p>' : ''}</div>${pager}`;
    }
    // 标签体系：导出后的大纲（同一上级合并，下级用“——”缩进）
    function outlineMarkup(tag, { exportView = true } = {}) {
      const rows = tag.rows.map((item, index) => `<tr class="depth-${item.depth} ${exportView && item.custom ? 'row-added' : ''}"><th>${index + 2}${exportView && item.custom ? '<em>新增</em>' : ''}</th>${item.cells.map((value, column) => `<td data-addr="${X().colName(column + 1)}${index + 2}" class="${focus === `${X().colName(column + 1)}${index + 2}` ? 'flash' : ''}" title="${esc(value)}">${column === 0 ? `<span class="outline-name">${esc(value)}</span>` : esc(value)}</td>`).join('')}</tr>`).join('');
      const deleted = exportView ? tag.deleted.map((key) => `<tr class="row-removed"><th>—<em>删除</em></th><td>${esc(key.split(' / ').pop())}</td><td>${key.split(' / ').length}级</td><td>${esc(key)}</td><td>导出时移除</td></tr>`).join('') : '';
      return `<div class="table-scroll board-scroll"><table class="board-table tag-outline"><thead><tr><th>行</th>${tag.headers.map((name, index) => `<th>${X().colName(index + 1)}<small>${esc(name)}</small></th>`).join('')}</tr></thead><tbody>${rows}${deleted}</tbody></table></div>`;
    }

    // ---------------------------------------------------------------- 回写预览看板
    function render() {
      const view = document.querySelector('#preview-view');
      const list = tabs();
      if (!list.some((tab) => tab.id === selected)) selected = state.config.sheet;
      const tab = list.find((item) => item.id === selected);
      const tag = tagInfo();
      const changes = allChanges();
      const editCount = changes.filter((change) => change.tab !== TAG_TAB).length;
      const sheet = state.workbook.sheets.find((item) => item.name === selected);
      const isTag = selected === TAG_TAB;
      const grid = isTag ? outlineMarkup(tag) : gridMarkup(sheet);
      const note = isTag ? `导出时整表改写为大纲：同一上级只写一次，下级用“——”缩进，并按级别分组${tag.isNew ? '；原表没有标签体系表，导出时新建' : ''}` : selected === state.config.sheet ? '原行保留：修改的单元格标黄，新增行标绿，清空的行置灰；悬停查看原内容' : tab.count ? '修改的单元格标黄' : '这张工作表导出时不变';
      const addedRows = state.addedRows.length, cleared = state.deletedRows.length;
      const cellCount = Object.keys(state.patches).length;
      const kind = document.body.classList.contains('text') ? 'text' : document.body.classList.contains('t2i') ? 't2i' : 'video';
      const extraExports = window.FramewordsIO?.exportButtonsMarkup(kind) || '';
      view.innerHTML = `<div class="mapping-page-heading"><div><h1>回写预览与多格式导出</h1><p>${esc(state.workbook.fileName)} · ${state.workbook.sheets.length} 个工作表 · <b>${editCount}</b> 处表格改动${tag ? ` · 问题标签体系 ${tag.rows.length} 项` : ''}</p></div><div class="preview-head-actions"><span class="board-legend-inline"><span class="legend chg">修改</span><span class="legend add">新增</span><span class="legend del">清空</span></span><button data-action="list">${esc(ctx.backLabel)}</button>${ctx.state?.row ? '<button data-action="work">返回标注</button>' : ''}${extraExports}<button class="primary" data-action="download">导出 .xlsx</button></div></div>
        <div class="mapping-workspace"><section class="unified-mapping-card">
          <div class="mapping-sheet-tabs" role="tablist" aria-label="导出的工作表">${list.map((item) => `<button role="tab" aria-selected="${item.id === selected}" data-board-tab="${esc(item.id)}">${esc(item.name)}${item.note ? `<small>${item.note}</small>` : ''}${item.count ? `<b>${item.count}</b>` : ''}</button>`).join('')}</div>
          <div class="unified-mapping-heading"><strong>${esc(isTag ? (tag.sheetName || '标签体系（新建）') : selected)}</strong><span>${note}</span>${isTag ? '' : '<label class="board-only"><input type="checkbox" data-board-only ' + (onlyChanged ? 'checked' : '') + '>只看有改动的行</label>'}</div>
          ${grid}
        </section>
        <aside class="mapping-sources board-side">
          <h3>导出概览</h3>
          <div class="board-stats"><div><strong>${cellCount}</strong><span>修改单元格</span></div><div class="add"><strong>${addedRows}</strong><span>新增行</span></div><div class="del"><strong>${cleared}</strong><span>清空行</span></div><div class="tag"><strong>${tag ? `+${tag.added} −${tag.deleted.length}` : '—'}</strong><span>标签体系</span></div></div>
          ${tag ? `<div class="board-tagline"><span>标签体系 一级 ${tag.counts[0]} · 二级 ${tag.counts[1]} · 三级 ${tag.counts[2]}</span><button type="button" data-board-tab="${TAG_TAB}">查看大纲 →</button></div>` : ''}
          <h3>改动清单 <small>${changes.length}</small></h3>
          <div class="board-changes">${changes.slice(0, MAX_LIST).map((change) => `<button type="button" data-board-jump="${esc(change.tab)}" data-board-cell="${esc(change.address)}"><b>${esc(change.sheet)} · ${esc(change.address)}</b><span>${esc(change.label || '')}</span><small>${change.original !== '' ? `<s>${esc(String(change.original).slice(0, 40))}</s> → ` : ''}${esc(String(change.value).slice(0, 60)) || '（清空）'}</small></button>`).join('') || '<p class="board-empty">还没有改动。</p>'}${changes.length > MAX_LIST ? `<p class="board-empty">还有 ${changes.length - MAX_LIST} 处，切换左侧工作表查看。</p>` : ''}</div>
          ${ctx.dropdownSummary()}
          <p class="board-foot">${ctx.foot}</p>
          <a class="board-qc-link" href="质检.html">导出后交给质检：质检入口 →</a>
        </aside></div>`;
      if (focus) requestAnimationFrame(() => { view.querySelector(`[data-addr="${focus}"]`)?.scrollIntoView({ block:'center', inline:'center' }); focus = null; });
    }

    document.addEventListener('click', (event) => {
      const target = event.target.closest?.('[data-board-tab],[data-board-jump],[data-board-step]');
      if (!target || !target.closest('#preview-view')) return;
      if (target.dataset.boardStep) { page += Number(target.dataset.boardStep); render(); return; }
      page = 0;
      if (target.dataset.boardTab) { selected = target.dataset.boardTab; focus = null; }
      else { selected = target.dataset.boardJump; const cell = target.dataset.boardCell; focus = /^[A-Z]+\d+$/.test(cell) ? cell : null; }
      render();
    });
    document.addEventListener('change', (event) => {
      if (event.target.matches?.('[data-board-page]')) { page = Math.floor(Number(event.target.value) || 1) - 1; render(); }
      if (event.target.matches?.('[data-board-only]')) { page = 0; onlyChanged = event.target.checked; render(); }
      if (event.target.matches?.('[data-mapping-tag-view]')) { rawTags = event.target.value === 'raw'; ctx.rerenderMapping(); }
    });

    // ---------------------------------------------------------------- 映射页：标签体系卡片与层级视图
    function tagCardMarkup() {
      if (!state.config.fields.tags) return `<div class="mapping-tag-card"><h4>标签体系</h4><p>还没有映射标签列。在左侧表格中把标签所在列选为“${esc(ctx.labels.tags)}”，这里会显示标签的层级。</p></div>`;
      const tag = tagInfo();
      const source = { dropdown:`来自 ${state.config.fields.tags} 列的 Excel 下拉`, sheet:`来自“${esc(state.config.tags)}”工作表`, list:'还没有标签体系，可在标注时新增' }[tag.mode];
      const preview = tag.rows.slice(0, 12).map((item) => `<li class="depth-${item.depth}${item.custom ? ' custom' : ''}"><span>${esc(item.path.at(-1))}</span><small>${item.depth}级</small></li>`).join('');
      return `<div class="mapping-tag-card"><h4>标签体系 <small>标签列 ${state.config.fields.tags}</small></h4><p>${source}</p>
        <div class="tag-levels"><span><b>${tag.counts[0]}</b>一级</span><span><b>${tag.counts[1]}</b>二级</span><span><b>${tag.counts[2]}</b>三级</span></div>
        ${preview ? `<ul class="tag-outline-mini">${preview}</ul>${tag.rows.length > 12 ? `<p>还有 ${tag.rows.length - 12} 个标签…</p>` : ''}` : ''}
        ${tagSheet() ? '<button type="button" class="mapping-preview-source" data-preview-source="tags">查看完整层级 →</button>' : ''}
        <p class="tag-card-note">标注时在编辑区右上角“标签体系选择”中勾选，可逐级新增、删除；导出时标签体系表合并为大纲。</p></div>`;
    }
    // 映射页预览标签体系表：默认按层级显示，可切换为原表
    function mappingTagPreview(rawMarkup) {
      const tag = tagInfo();
      const toggle = `<span class="mapping-tag-toggle"><label><input type="radio" name="mapping-tag-view" data-mapping-tag-view value="tree" ${rawTags ? '' : 'checked'}>层级视图</label><label><input type="radio" name="mapping-tag-view" data-mapping-tag-view value="raw" ${rawTags ? 'checked' : ''}>原表</label></span>`;
      if (!tag || !tag.rows.length) return { toggle:'', body:rawMarkup() };
      return { toggle, body:rawTags ? rawMarkup() : outlineMarkup(tag, { exportView:false }) };
    }

    return { render, tagCardMarkup, mappingTagPreview, reset:() => { selected = null; onlyChanged = false; focus = null; } };
  }

  window.FramewordsBoard = { create };
})();
