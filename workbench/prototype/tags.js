/* 剪迹 · 视频、文生图与文本工作台共用的标签体系
 * 标签树最多三级：基础标签（原表标签列的下拉，或标签体系工作表）＋ 新增 − 删除。
 * 标签值的写法：原表下拉的选项带“【维度】”时写为“【一级】二级 / 三级”（与原表一致），否则写为“一级 / 二级 / 三级”。
 * 导出时标签体系工作表改写为大纲：同一上级只出现一次，下级用“——”占位缩进，并按级别设置 Excel 行分组。
 */
(function () {
  'use strict';
  const SEP = ' / ', DASH = '——', MAX_DEPTH = 3;
  const LEVEL_HEADERS = ['一级标签', '二级标签', '三级标签'];
  const OUTLINE_HEADERS = ['标签层级', '级别', '完整路径', '说明'];
  const BAD_NAME = /[,，、;；"【】/]/;
  const TAG_FREQ_KEY = 'jianji-tag-freq-v1';
  const keyOf = (path) => path.join(SEP);
  const splitTags = (value) => String(value || '').split(/[、,，;；]/).map((tag) => tag.trim()).filter(Boolean);
  const within = (path, prefix) => path.length >= prefix.length && prefix.every((part, i) => path[i] === part);
  const readFreq = () => { try { return JSON.parse(localStorage.getItem(TAG_FREQ_KEY) || '{}') || {}; } catch { return {}; } };
  const bumpFreq = (val) => {
    if (!val) return;
    const map = readFreq();
    map[val] = (map[val] || 0) + 1;
    try { localStorage.setItem(TAG_FREQ_KEY, JSON.stringify(map)); } catch {}
  };

  // “【维度】项 / 子项”或“一级 / 二级 / 三级”拆成路径。
  function optionPath(option) {
    const parts = (text) => String(text).split(SEP).map((part) => part.trim()).filter(Boolean);
    const match = String(option).match(/^【([^】]+)】(.*)$/);
    return (match ? [match[1].trim(), ...parts(match[2])] : parts(option)).slice(0, MAX_DEPTH);
  }
  // style：'bracket' 为“【一级】二级 / 三级”，'slash' 为“一级 / 二级 / 三级”。
  const valueOfPath = (path, style) => style === 'bracket' && path.length > 1 ? `【${path[0]}】${path.slice(1).join(SEP)}` : path.join(SEP);

  // 标签体系表的三种写法：大纲（完整路径列或“——”占位）、一级/二级/三级标签列、单列。
  function parseSheet(rows) {
    const header = (rows[0] || []).map((cell) => String(cell.value ?? '').trim());
    const col = (label) => header.indexOf(label);
    const noteAt = col('说明');
    const text = (row, index) => index >= 0 ? String(row[index]?.value ?? '').trim() : '';
    const body = rows.slice(1), out = [];
    if (col('完整路径') >= 0) {
      for (const row of body) {
        const path = text(row, col('完整路径')).split(SEP).map((part) => part.trim()).filter(Boolean).slice(0, MAX_DEPTH);
        if (path.length) out.push({ path, note:text(row, noteAt) });
      }
      return out;
    }
    const levels = LEVEL_HEADERS.map(col);
    if (levels[0] >= 0) {
      let parent = [];
      for (const row of body) {
        const path = [];
        for (let level = 0; level < MAX_DEPTH && levels[level] >= 0; level++) {
          const value = text(row, levels[level]);
          if (value) path.push(value);
          else if (parent[level] && levels.slice(level + 1).some((index) => text(row, index))) path.push(parent[level]);
          else break;
        }
        parent = path;
        if (path.length) out.push({ path, note:text(row, noteAt) });
      }
      return out;
    }
    const at = Math.max(0, col('标签层级')), stack = [];
    for (const row of body) {
      const raw = String(row[at]?.value ?? '');
      const name = raw.replace(/^[\s—]+/, '').trim();
      if (!name) continue;
      const depth = Math.min(MAX_DEPTH - 1, Math.round((raw.match(/^\s*(—*)/)[1].length) / 2), stack.length);
      stack.length = depth; stack.push(name);
      out.push({ path:[...stack], note:text(row, noteAt) });
    }
    return out;
  }

  /**
   * ctx：state, $, escapeHtml, toast, auxiliaryRows, sourceDropdown, fieldAddress, cellReadOnly, valueOf, setField,
   *      taskRows, saveDraft, renderEditor, openPanel
   */
  function create(ctx) {
    const { state, $ } = ctx;
    const esc = ctx.escapeHtml;
    const X = () => window.FramewordsXlsx;
    // 一行可能有多处标签（文本标注的多轮对话每轮一列）：ctx.tagValues 返回整行用到的标签
    const tagsOf = (row) => ctx.tagValues ? ctx.tagValues(row) : splitTags(ctx.valueOf('tags', row));
    const tagSheet = () => state.workbook?.sheets.find((sheet) => sheet.name === state.config?.tags);
    const mode = () => ctx.sourceDropdown('tags') ? 'dropdown' : tagSheet() ? 'sheet' : 'list';
    const now = () => new Date().toLocaleString('zh-CN', { hour12:false });
    let quickOrder;

    const sheetEntries = () => tagSheet() ? parseSheet(ctx.auxiliaryRows('tags')) : [];
    const styleOf = (m) => m === 'dropdown' && ctx.sourceDropdown('tags').options.some((option) => /^【[^】]+】/.test(option)) ? 'bracket' : 'slash';
    function baseEntries(m) {
      if (m !== 'dropdown') return sheetEntries();
      // 原表下拉为准；同时有标签体系表时沿用表中的说明。
      const notes = new Map(sheetEntries().map((entry) => [keyOf(entry.path), entry.note]));
      return ctx.sourceDropdown('tags').options.map((option) => { const path = optionPath(option); return { path, value:option, note:notes.get(keyOf(path)) || '' }; });
    }

    // 合并后的标签树。节点：name, path, depth, value, note, base（来自原表）, custom（新增）, selectable, children
    function build() {
      const m = state.workbook && state.config ? mode() : 'list';
      const style = styleOf(m);
      const deleted = new Set(state.deletedTags || []);
      const root = { path:[], depth:0, children:new Map() };
      const gone = (path) => path.some((_, i) => deleted.has(keyOf(path.slice(0, i + 1))));
      const put = (entry, custom) => {
        const path = entry.path.slice(0, MAX_DEPTH);
        if (!path.length || gone(path)) return;
        let node = root;
        path.forEach((name, i) => {
          if (!node.children.has(name)) node.children.set(name, { name, path:path.slice(0, i + 1), depth:i + 1, children:new Map(), base:!custom, custom, note:'' });
          node = node.children.get(name);
        });
        if (!custom) { node.base = true; node.custom = false; }
        if (entry.value) node.value = entry.value;
        if (entry.note && !node.note) node.note = entry.note;
      };
      baseEntries(m).forEach((entry) => put(entry, false));
      (state.customTags || []).forEach((tag) => put({ path:tag.path || optionPath(tag.value), value:tag.value }, true));
      const flat = [];
      const walk = (node) => {
        for (const child of node.children.values()) {
          child.value ||= valueOfPath(child.path, style);
          // “【维度】”写法下，一级标签有下级时只作为维度分组，不能单独勾选。
          child.selectable = style !== 'bracket' || child.depth > 1 || !child.children.size;
          flat.push(child); walk(child);
        }
      };
      walk(root);
      return { mode:m, style, root, flat };
    }
    const find = (root, path) => path.reduce((node, name) => node?.children.get(name), root);
    const descendants = (node) => [...node.children.values()].flatMap((child) => [child, ...descendants(child)]);

    function options() {
      const tree = build();
      const values = tree.flat.filter((node) => node.selectable).map((node) => node.value);
      const source = tree.mode === 'dropdown' ? ctx.sourceDropdown('tags').options : [];
      return {
        options:values, fromSource:tree.mode === 'dropdown', sourceOptions:source,
        custom:tree.flat.filter((node) => node.custom && node.selectable).map((node) => node.value),
        deleted:source.filter((option) => !values.includes(option)),
      };
    }
    function separator() {
      const values = ctx.taskRows().map((row) => ctx.valueOf('tags', row)).filter(Boolean);
      return X() ? X().detectSeparator(values, !!ctx.sourceDropdown('tags')) : '、';
    }
    // 标签下拉需要按工作台选项重写：选项有增删，或原下拉引用的是即将改写的标签体系表。
    function dropdownRewrite() {
      const { options:values, fromSource, sourceOptions } = options();
      if (!fromSource) return false;
      const source = new Set(sourceOptions);
      const changed = values.length !== source.size || values.some((value) => !source.has(value));
      return changed || (!!tagSheet() && !/^"/.test(ctx.sourceDropdown('tags').formula || '"'));
    }

    // ---------------------------------------------------------------- 标签面板
    function nodeMarkup(node, chosen, readOnly) {
      return [...node.children.values()].map((child) => {
        const path = esc(JSON.stringify(child.path));
        const box = child.selectable ? `<input type="checkbox" data-tag="${esc(child.value)}" ${chosen.includes(child.value) ? 'checked' : ''} ${readOnly ? 'disabled' : ''}>` : '<i class="tag-group-dot" aria-hidden="true"></i>';
        const tools = `<span class="tag-node-tools">${child.depth < MAX_DEPTH ? `<button type="button" data-tag-add="${path}" title="在“${esc(child.name)}”下新增${child.depth + 1}级标签" aria-label="在${esc(child.name)}下新增${child.depth + 1}级标签">＋</button>` : ''}<button type="button" class="tag-del" data-tag-del="${path}" title="删除“${esc(child.name)}”${child.children.size ? '及其下级' : ''}" aria-label="删除标签${esc(child.name)}">×</button></span>`;
        const row = `<div class="tag-node-row ${child.selectable && chosen.includes(child.value) ? 'checked' : ''}"><label class="tag-node-label">${box}<span>${esc(child.name)}</span></label><small class="tag-level level-${child.depth}">${child.depth}级</small>${child.custom ? '<em class="tag-custom">新增</em>' : ''}${tools}</div>`;
        return `<div class="tag-node depth-${child.depth}">${row}${child.children.size ? `<div class="tag-node-children">${nodeMarkup(child, chosen, readOnly)}</div>` : ''}</div>`;
      }).join('');
    }
    function render() {
      const address = ctx.fieldAddress('tags');
      if (!address) return '<p class="muted">未映射标签列，请先在字段映射中指定。</p>';
      const tree = build(), readOnly = ctx.cellReadOnly(address);
      const chosen = splitTags(ctx.valueOf('tags'));
      const known = new Set(tree.flat.filter((node) => node.selectable).map((node) => node.value));
      const unmatched = chosen.filter((value) => !known.has(value));
      const counts = [1, 2, 3].map((depth) => tree.flat.filter((node) => node.depth === depth).length);
      const source = { dropdown:`选项来自原表 ${state.config.fields.tags} 列的下拉${tree.style === 'bracket' ? '，一级标签作为维度分组' : ''}`, sheet:`来自“${esc(state.config.tags)}”工作表`, list:'当前没有标签体系表，导出时新建“标签体系”工作表' }[tree.mode];
      const changes = (state.customTags?.length ? ` · 新增 ${state.customTags.length}` : '') + (state.deletedTags?.length ? ` · 删除 ${state.deletedTags.length}` : '');
      return `<p class="tag-source-note">${source}；多选时用“${esc(separator())}”连接。</p>`
        + `<div class="tag-tree-toolbar"><button type="button" data-tag-add="[]">＋ 一级标签</button><span>一级 ${counts[0]} · 二级 ${counts[1]} · 三级 ${counts[2]}${changes}</span></div>`
        + `<div class="tag-tree tag-tree-editor">${tree.flat.length ? nodeMarkup(tree.root, chosen, readOnly) : '<p class="tag-tree-empty">还没有标签，点“＋ 一级标签”开始建立标签体系。</p>'}`
        + `${unmatched.length ? `<div class="legacy-tags"><span>原有标签（不在标签体系中，保留原值）</span>${unmatched.map((tag) => `<label class="tag-tree-choice"><input type="checkbox" data-tag="${esc(tag)}" checked ${readOnly ? 'disabled' : ''}>${esc(tag)}</label>`).join('')}</div>` : ''}</div>`
        + (readOnly ? '<p class="muted">标签单元格为公式、合并或受保护单元格，只能查看。</p>' : '');
    }
    // 工具栏中的标签体系概览：统计、新增与删除的标签（可撤销）。
    function renderSummary() {
      const list = $('#custom-tag-list');
      if (!list) return;
      if (!state.workbook || !ctx.fieldAddress('tags')) { list.innerHTML = '<p class="custom-tag-empty">映射标签列后可用</p>'; return; }
      // 工具栏很窄：只放三级数量、管理入口，以及本次新增/删除的标签（最多各显示 3 个）。
      const tree = build();
      const counts = [1, 2, 3].map((depth) => tree.flat.filter((node) => node.depth === depth).length);
      const added = tree.flat.filter((node) => node.custom), deleted = state.deletedTags || [];
      const chip = (node) => `<span class="tag-mini-chip" title="新增${node.depth}级：${esc(node.path.join(SEP))}"><i>${node.depth}</i><span>${esc(node.name)}</span><button type="button" data-tag-del="${esc(JSON.stringify(node.path))}" aria-label="删除标签${esc(node.name)}">×</button></span>`;
      const gone = (key) => `<span class="tag-mini-chip removed" title="已删除：${esc(key)}，点 ↺ 恢复"><span>${esc(key.split(SEP).pop())}</span><button type="button" data-tag-restore="${esc(key)}" aria-label="恢复标签${esc(key)}">↺</button></span>`;
      const more = (n) => n > 3 ? `<button type="button" class="tag-mini-more" data-action="tags">还有 ${n - 3} 个 ›</button>` : '';
      list.innerHTML = `<div class="tag-mini-levels" title="一级 ${counts[0]} · 二级 ${counts[1]} · 三级 ${counts[2]}">${counts.map((count, index) => `<span><b>${count}</b>${['一级', '二级', '三级'][index]}</span>`).join('')}</div>
        <button type="button" class="tag-mini-manage" data-action="tags" title="打开标签面板：勾选标签，给任一标签加下级或删除">管理标签 ›</button>
        ${added.length ? `<div class="tag-mini-group"><small>新增 ${added.length}</small>${added.slice(0, 3).map(chip).join('')}${more(added.length)}</div>` : ''}
        ${deleted.length ? `<div class="tag-mini-group"><small>已删除 ${deleted.length}</small>${deleted.slice(0, 3).map(gone).join('')}${more(deleted.length)}</div>` : ''}`;
    }
    function refresh() { if (state.row) ctx.renderEditor(); else { renderSummary(); const panel = $('#tag-system-content'); if (panel) panel.innerHTML = render(); } }

    // ---------------------------------------------------------------- 新增 / 删除 / 恢复
    let reopenPanel = false;
    function openAdd(parent = []) {
      if (!state.workbook || !ctx.fieldAddress('tags')) { ctx.needMapping ? ctx.needMapping('还没有映射标签列', '在映射页把标签所在的列选为“标签”，才能新增和管理标签。') : ctx.toast('请先在字段映射中指定标签列。'); return; }
      const tree = build();
      reopenPanel = !!$('#tag-system-menu')?.matches(':popover-open');
      const select = $('#custom-tag-parent');
      select.innerHTML = '<option value="[]">无（作为一级标签）</option>' + tree.flat.filter((node) => node.depth < MAX_DEPTH).map((node) => `<option value="${esc(JSON.stringify(node.path))}">${DASH.repeat(node.depth - 1)}${esc(node.name)}（${node.depth}级）</option>`).join('');
      select.value = JSON.stringify(parent);
      if (select.selectedIndex < 0) select.value = '[]';
      $('#custom-tag-name').value = ''; $('#custom-tag-error').textContent = '';
      $('#custom-tag-mode').textContent = {
        dropdown:`新标签加入标签列（${state.config.fields.tags}列）的下拉选项，导出时同步到 Excel 下拉和“标签体系”表。`,
        sheet:`新标签写入“${state.config.tags}”工作表，导出时整表按层级合并显示，并加入导出的标签下拉。`,
        list:'当前没有标签体系表，导出时新建“标签体系”工作表，并加入导出的标签下拉。',
      }[tree.mode];
      updateLevelHint();
      $('#custom-tag-dialog').showModal(); $('#custom-tag-name').focus();
    }
    function updateLevelHint() {
      const depth = JSON.parse($('#custom-tag-parent').value || '[]').length + 1;
      const hint = $('#custom-tag-level');
      if (hint) hint.textContent = `将新增为 ${depth} 级标签${depth === MAX_DEPTH ? '（最多三级）' : ''}`;
    }
    function save() {
      const parent = JSON.parse($('#custom-tag-parent').value || '[]');
      const name = $('#custom-tag-name').value.trim();
      const fail = (message) => { $('#custom-tag-error').textContent = message; };
      if (!name) return fail('请填写标签名称。');
      if (BAD_NAME.test(name)) return fail('名称中不能包含逗号、顿号、分号、斜杠、引号或【】，它们用于分隔多个标签和层级。');
      if (parent.length >= MAX_DEPTH) return fail('最多三级标签。');
      const tree = build(), path = [...parent, name], key = keyOf(path);
      const deleted = state.deletedTags ||= [];
      let restored = false;
      if (deleted.includes(key)) { deleted.splice(deleted.indexOf(key), 1); restored = true; }
      else if (find(tree.root, path)) return fail('标签体系中已有这个标签。');
      else (state.customTags ||= []).push({ value:valueOfPath(path, tree.style), path, at:now() });
      const node = find(build().root, path);
      if ($('#custom-tag-apply').checked && state.row && node?.selectable && !ctx.cellReadOnly(ctx.fieldAddress('tags'))) {
        const current = splitTags(ctx.valueOf('tags'));
        if (!current.includes(node.value)) ctx.setField('tags', [...current, node.value].join(separator()));
      }
      if (!ctx.saveDraft()) return;
      $('#custom-tag-dialog').close();
      refresh();
      ctx.toast(restored ? `已恢复${path.length}级标签“${name}”。` : `已新增${path.length}级标签“${path.join(' › ')}”，导出时同步到标签体系和标签下拉。`);
    }
    function remove(path, confirmed = false) {
      const tree = build(), node = find(tree.root, path);
      if (!node) return;
      const subtree = [node, ...descendants(node)];
      const values = new Set(subtree.map((item) => item.value));
      const usedRows = ctx.taskRows().filter((row) => tagsOf(row).some((value) => values.has(value)));
      if (usedRows.length) { blockedDelete(node, subtree, values, usedRows, path); return; }
      if (!confirmed && subtree.length > 1 && !window.confirm(`删除“${node.name}”及其下的 ${subtree.length - 1} 个标签？`)) return;
      state.customTags = (state.customTags || []).filter((tag) => {
        if (!within(tag.path || optionPath(tag.value), path)) return true;
        if (tag.sheetPath && state.termEdits?.[tag.sheetPath]) delete state.termEdits[tag.sheetPath][tag.sheetRow]; // v1.10 草稿写在标签表中的行
        return false;
      });
      // 去掉新增的部分后仍然存在，说明来自原表：记为删除。
      if (find(build().root, path)) {
        const key = keyOf(path);
        state.deletedTags = [...(state.deletedTags || []).filter((item) => !within(item.split(SEP), path)), key];
      }
      ctx.saveDraft(); refresh();
      ctx.toast(`已删除“${node.name}”${subtree.length > 1 ? `及其下 ${subtree.length - 1} 个标签` : ''}，导出时同步到标签体系和标签下拉。`);
    }
    // 标签正在被使用：列出每一条，可逐条定位，也可一键从这些标注中移除后删除。
    function blockedDelete(node, subtree, values, rows, path) {
      const scope = subtree.length > 1 ? '或它的下级标签' : '';
      if (!window.FramewordsIssues) { ctx.toast(`有 ${rows.length} 条标注正在使用“${node.name}”${scope}，请先取消勾选再删除。`); return; }
      // 打开条目后编辑区可能再刷新一次（例如图片加载完成），稍等再高亮该标签
      const locateNode = () => setTimeout(() => window.FramewordsIssues.flash([...document.querySelectorAll('#tag-system-content [data-tag-del]')].find((button) => button.dataset.tagDel === JSON.stringify(path))?.closest('.tag-node-row')), 350);
      window.FramewordsIssues.show({
        title:`“${node.name}”${scope}正在被 ${rows.length} 条标注使用`,
        intro:'删除前要先在这些标注里取消勾选。可以点“定位”逐条处理（会打开那一条和标签面板），也可以一键从这些标注中移除后直接删除，这些条目的保存状态不变。',
        items:rows.map((row) => ({
          title:`第${row}行${ctx.rowLabel ? ` · ${ctx.rowLabel(row)}` : ''}`, badge:row === state.row ? '当前条目' : '',
          detail:`用到：${[...new Set(tagsOf(row).filter((value) => values.has(value)))].join('、')}`,
          locateText:'定位', locate:() => { if (state.row !== row) ctx.openRow(row); if (state.row === row) { ctx.openPanel(); locateNode(); } },
        })),
        fixes:ctx.setFieldAt || ctx.removeTags ? [{ text:`从这 ${rows.length} 条中移除并删除`, primary:true, danger:true, run:() => {
          for (const row of rows) { if (ctx.removeTags) ctx.removeTags(row, values); else ctx.setFieldAt('tags', row, splitTags(ctx.valueOf('tags', row)).filter((value) => !values.has(value)).join(separator())); }
          ctx.saveDraft(); remove(path, true);
        } }] : [],
      });
    }
    function restore(key) {
      state.deletedTags = (state.deletedTags || []).filter((item) => item !== key);
      ctx.saveDraft(); refresh(); ctx.toast(`已恢复“${key}”。`);
    }

    // ---------------------------------------------------------------- 导出
    function outlineRows() {
      const tree = build();
      return tree.flat.map((node) => ({ depth:node.depth, cells:[DASH.repeat(node.depth - 1) + node.name, `${node.depth}级`, node.path.join(SEP), node.note || (node.custom ? '自定义标签' : '')] }));
    }
    // 标签体系表改写为大纲；没有标签体系表时新建“标签体系”工作表。返回工作表名。
    function exportSheet(parts) {
      if (!state.workbook || !ctx.fieldAddress('tags')) return null;
      const rows = outlineRows();
      if (!rows.length) return null;
      const xml = X().sheetXml([OUTLINE_HEADERS, ...rows.map((row) => row.cells)], [30, 8, 36, 18], { levels:[0, ...rows.map((row) => row.depth - 1)] });
      const sheet = tagSheet();
      if (sheet) { X().replaceSheet(parts, sheet.path, xml); return sheet.name; }
      return X().addSheets(parts, [{ name:'标签体系', xml }])[0];
    }
    function previewRows() {
      if (!state.workbook || !ctx.fieldAddress('tags')) return [];
      const tree = build();
      if (!tree.flat.length) return [];
      const sheet = tagSheet()?.name || '标签体系（新建）';
      return [
        ...tree.flat.filter((node) => node.custom).map((node) => ({ sheet, address:`${node.depth}级`, label:'新增标签', original:'新增', value:node.path.join(SEP) })),
        ...(state.deletedTags || []).map((key) => ({ sheet, address:'删除', label:'删除标签', original:key, value:'' })),
        { sheet, address:'整表', label:'标签体系大纲', original:tagSheet() ? '原表格式' : '', value:`同一上级合并，下级用“——”缩进：共 ${tree.flat.length} 个标签` },
      ];
    }

    function rankedQuickNodes(pool, max) {
      const candidates = new Map(pool.map(node => [node.value, node]));
      const signature = JSON.stringify([...candidates.keys()]);
      if (quickOrder && quickOrder.workbook === state.workbook && quickOrder.signature === signature && quickOrder.max === max) {
        return quickOrder.values.map(value => candidates.get(value));
      }
      const freq = readFreq();
      const sheetCounts = new Map();
      if (state.workbook) {
        for (const r of ctx.taskRows()) {
          for (const t of tagsOf(r)) sheetCounts.set(t, (sheetCounts.get(t) || 0) + 1);
        }
      }
      const score = value => (sheetCounts.get(value) || 0) * 2 + (freq[value] || 0);
      const values = [...candidates.keys()].sort((a, b) => score(b) - score(a)).slice(0, max);
      // 只在工作簿或可用标签变化时确定编号，勾选时频次变化不会移动按钮。
      quickOrder = { workbook:state.workbook, max, signature, values };
      return values.map(value => candidates.get(value));
    }

    function tagPill({value, path, note, num = 0}, active, readOnly) {
      const label = path.slice(-2).join(' / ') || value;
      const shortcut = num ? `data-tag-shortcut="${num}" aria-keyshortcuts="Shift+${num}"` : '';
      const title = num ? `${note}（Shift+${num}）` : note;
      return `<button type="button" class="quick-tag-pill${active ? ' chosen' : ''}" data-quick-tag="${esc(value)}" ${shortcut} aria-pressed="${active}" ${readOnly ? 'disabled' : ''} title="${esc(title)}">${num ? `<i>${num}</i>` : ''}<span>${esc(label)}</span></button>`;
    }

    function quickMarkup({ label = '问题标签', max = 9, error = '' } = {}) {
      const address = ctx.fieldAddress('tags');
      if (!address) return '';
      const tree = build();
      const readOnly = ctx.cellReadOnly(address);
      const chosen = splitTags(ctx.valueOf('tags'));
      const selectable = tree.flat.filter((node) => node.selectable);
      const leaves = selectable.filter((node) => !node.children.size);
      const pool = leaves.length >= Math.min(4, selectable.length) ? [...leaves, ...selectable.filter((n) => n.children.size)] : selectable;
      const top = rankedQuickNodes(pool, max).map((node, i) => ({ ...node, note:node.note || node.path.join(' / '), num:i+1 }));
      const shownValues = new Set(top.map((item) => item.value));
      for (const val of chosen) {
        if (shownValues.has(val)) continue;
        const found = selectable.find((n) => n.value === val);
        top.push({ value:val, path:found?.path || optionPath(val), note:found?.note || val });
        shownValues.add(val);
      }

      const pills = top.map(item => tagPill(item, chosen.includes(item.value), readOnly)).join('');

      return `<div class="field-heading"><span>${esc(label)}</span><small class="tag-picked-count" ${chosen.length ? '' : 'hidden'}>已选 ${chosen.length}</small><span class="cell-origin">${esc(address)}</span></div>
        <div class="quick-tag-pills${error ? ' invalid' : ''}" data-field="tags">
          ${pills || '<span class="quick-tag-empty">暂无常用问题标签，点右侧 ＋ 添加</span>'}
          <button type="button" class="quick-tag-more" data-action="tags" title="展开全部问题标签体系（共 ${selectable.length} 项）" aria-label="展开全部问题标签">⋯</button>
          <button type="button" class="quick-tag-add" data-action="new-custom-tag" title="新增自定义问题标签" aria-label="新增自定义问题标签">＋</button>
        </div>
        ${error ? `<span class="field-error">⚠ ${esc(error)}</span>` : ''}`;
    }

    function applyTagSelection(values) {
      ctx.setField('tags', values.join(separator()));
      const selected = new Set(splitTags(ctx.valueOf('tags')));
      const list = $('.quick-tag-pills');
      if (list) {
        const shown = new Set();
        for (const pill of list.querySelectorAll('[data-quick-tag]')) {
          const value = pill.dataset.quickTag;
          const active = selected.has(value);
          shown.add(value);
          pill.classList.toggle('chosen', active);
          pill.setAttribute('aria-pressed', String(active));
        }
        for (const value of selected) {
          if (shown.has(value)) continue;
          list.querySelector('.quick-tag-empty')?.remove();
          list.querySelector('.quick-tag-more')?.insertAdjacentHTML('beforebegin', tagPill({ value, path:optionPath(value), note:value }, true, false));
        }
        const count = list.previousElementSibling.querySelector('.tag-picked-count');
        count.textContent = `已选 ${selected.size}`;
        count.hidden = !selected.size;
      }
      for (const box of document.querySelectorAll('#tag-system-content input[data-tag]')) {
        box.checked = selected.has(box.dataset.tag);
        box.closest('.tag-node-row')?.classList.toggle('checked', box.checked);
      }
      ctx.onTagChange?.(list);
    }

    function toggleQuickTag(val) {
      const address = ctx.fieldAddress('tags');
      if (!address || ctx.cellReadOnly(address)) { ctx.toast('当前问题标签列只读或未映射。'); return; }
      const current = splitTags(ctx.valueOf('tags'));
      const adding = !current.includes(val);
      const next = adding ? [...current, val] : current.filter((item) => item !== val);
      if (adding) bumpFreq(val);
      applyTagSelection(next);
    }

    document.addEventListener('click', (event) => {
      const quick = event.target.closest?.('[data-quick-tag]');
      if (quick) {
        toggleQuickTag(quick.dataset.quickTag);
        return;
      }
      const button = event.target.closest?.('[data-tag-add],[data-tag-del],[data-tag-restore]');
      if (!button) return;
      if (button.dataset.tagAdd !== undefined) openAdd(JSON.parse(button.dataset.tagAdd));
      else if (button.dataset.tagDel !== undefined) remove(JSON.parse(button.dataset.tagDel));
      else restore(button.dataset.tagRestore);
    });
    document.addEventListener('change', event => {
      if (!event.target.matches?.('#tag-system-content input[data-tag]')) return;
      const checked = [...document.querySelectorAll('#tag-system-content input[data-tag]:checked')];
      applyTagSelection(checked.map(input => input.dataset.tag));
    });
    document.addEventListener('keydown', (event) => {
      if (state.view !== 'work' || event.isComposing || event.defaultPrevented || event.ctrlKey || event.metaKey || event.altKey || $('dialog[open]')) return;
      const target = event.target instanceof Element ? event.target : document.body;
      if (target.closest('input,textarea,select,[contenteditable]')) return;
      const popup = $(':popover-open');
      if (popup && popup.id !== 'tag-system-menu') return;
      const menu = $('#tag-system-menu');
      const treeOpen = menu && !menu.hidden && (!menu.hasAttribute('popover') || menu === popup);
      const focused = target.closest('.quick-tag-pills');
      if (!event.shiftKey && !focused && !treeOpen) return;
      const digit = event.shiftKey ? /^(?:Digit|Numpad)([1-9])$/.exec(event.code)?.[1] : /^[1-9]$/.test(event.key) && event.key;
      if (!digit) return;
      const button = $(`[data-tag-shortcut="${digit}"]:not(:disabled)`);
      if (!button?.getClientRects().length) return;
      event.preventDefault();
      if (!event.repeat) button.click();
    });
    $('#custom-tag-form')?.addEventListener('submit', (event) => { event.preventDefault(); save(); });
    $('#custom-tag-parent')?.addEventListener('change', updateLevelHint);
    $('#custom-tag-dialog')?.addEventListener('close', () => { if (reopenPanel && state.row) { reopenPanel = false; ctx.openPanel(); } });

    // 导出看板与映射页使用：导出后的大纲行、删除的标签、按级别计数
    function board() {
      const tree = build();
      return {
        mode:tree.mode, style:tree.style, sheetName:tagSheet()?.name || '', isNew:!tagSheet(), headers:OUTLINE_HEADERS,
        rows:tree.flat.map((node) => ({ depth:node.depth, custom:!!node.custom, path:node.path, cells:[DASH.repeat(node.depth - 1) + node.name, `${node.depth}级`, node.path.join(SEP), node.note || (node.custom ? '自定义标签' : '')] })),
        deleted:[...(state.deletedTags || [])],
        counts:[1, 2, 3].map((depth) => tree.flat.filter((node) => node.depth === depth).length),
        added:tree.flat.filter((node) => node.custom).length,
      };
    }

    return { build, paths:() => build().flat.map((node) => node.path), options, separator, splitTags, render, renderSummary, quickMarkup, toggleQuickTag, bumpFreq, openAdd, remove, restore, dropdownRewrite, exportSheet, previewRows, mode, board };
  }

  window.FramewordsTags = { create, parseSheet, optionPath, OUTLINE_HEADERS, SEP, DASH };
})();
