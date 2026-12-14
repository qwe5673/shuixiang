(() => {
  'use strict';
  // 剪迹 Excel 工具：读取“数据验证”下拉选项、导出时写入/延伸下拉、在工作簿末尾追加工作表。
  // 视频、文生图工作台和质检模块共用。
  const colNum = (column) => [...column].reduce((sum, char) => sum * 26 + char.charCodeAt(0) - 64, 0);
  const colName = (n) => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };
  const xmlText = (value) => String(value ?? '').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').replace(/[&<>"]/g, (char) => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;' }[char]));
  const unescapeXml = (value) => String(value ?? '').replace(/&(lt|gt|quot|apos|amp|#(\d+)|#x([0-9a-f]+));/gi, (whole, name, dec, hex) => dec ? String.fromCodePoint(Number(dec)) : hex ? String.fromCodePoint(parseInt(hex, 16)) : ({ lt:'<', gt:'>', quot:'"', apos:"'", amp:'&' }[name.toLowerCase()]));
  const INLINE_LIMIT = 255; // Excel 数据验证中直接写入的选项列表最长 255 个字符

  // ---------------------------------------------------------------- 读取
  function parseRange(text) {
    const match = String(text).replace(/\$/g, '').match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
    if (!match) return null;
    const c1 = colNum(match[1]), r1 = Number(match[2]), c2 = match[3] ? colNum(match[3]) : c1, r2 = match[4] ? Number(match[4]) : r1;
    return { c1:Math.min(c1, c2), c2:Math.max(c1, c2), r1:Math.min(r1, r2), r2:Math.max(r1, r2) };
  }
  // 返回工作表中所有“序列”类型的数据验证：普通写法与 Excel 2010 扩展写法（x14）都支持。
  function parseValidations(xml) {
    const list = [];
    for (const match of String(xml).matchAll(/<((?:[\w]+:)?)dataValidation\b([^>]*)>([\s\S]*?)<\/\1dataValidation>/g)) {
      const attrs = match[2], body = match[3];
      if ((attrs.match(/\btype="([^"]+)"/)?.[1] || '') !== 'list') continue;
      const x14 = match[1] === 'x14:';
      const sqref = x14 ? body.match(/<(?:[\w]+:)?sqref>([^<]*)</)?.[1] : attrs.match(/\bsqref="([^"]*)"/)?.[1];
      const formula = x14 ? body.match(/<(?:[\w]+:)?f>([\s\S]*?)<\/(?:[\w]+:)?f>/)?.[1] : body.match(/<(?:[\w]+:)?formula1>([\s\S]*?)<\/(?:[\w]+:)?formula1>/)?.[1];
      if (!sqref || formula === undefined) continue;
      list.push({ ranges:sqref.trim().split(/\s+/).map(parseRange).filter(Boolean), formula:unescapeXml(formula).trim(), x14, showErrorMessage:!/\bshowErrorMessage="(0|false)"/.test(attrs) });
    }
    return list;
  }
  function definedNames(parts) {
    const path = Object.keys(parts).find((name) => /(^|\/)workbook\.xml$/.test(name));
    if (!path) return {};
    const xml = fflate.strFromU8(parts[path]);
    return Object.fromEntries([...xml.matchAll(/<(?:[\w]+:)?definedName\b[^>]*\bname="([^"]+)"[^>]*>([\s\S]*?)<\/(?:[\w]+:)?definedName>/g)].map((match) => [match[1], unescapeXml(match[2]).trim()]));
  }
  // 把下拉公式解析为选项数组：直接写入的列表、单元格区域（可跨表）、定义的名称。
  function resolveOptions(formula, ctx, depth = 0) {
    let text = String(formula || '').trim().replace(/^=/, '');
    if (!text || depth > 3) return [];
    if (text.startsWith('"')) return text.replace(/^"|"$/g, '').split(',').map((item) => item.trim()).filter(Boolean);
    const ref = text.match(/^(?:(?:'((?:[^']|'')+)'|([^'!]+))!)?(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/);
    if (ref) {
      const sheetName = (ref[1] ? ref[1].replace(/''/g, "'") : ref[2]) || ctx.sheetName;
      const sheet = ctx.sheets.find((item) => item.name === sheetName);
      const range = parseRange(ref[3]);
      if (!sheet || !range) return [];
      const values = [];
      for (let r = range.r1; r <= range.r2; r++) for (let c = range.c1; c <= range.c2; c++) {
        const value = String(sheet.cells.get(`${colName(c)}${r}`)?.value ?? '').trim();
        if (value) values.push(value);
      }
      return values;
    }
    const named = (ctx.names ||= definedNames(ctx.parts || {}))[text];
    return named ? resolveOptions(named, ctx, depth + 1) : [];
  }
  // 某一列在数据行上的下拉：返回 { options, range, showErrorMessage } 或 null。
  // The validation definition and its source cells belong to the imported workbook.
  // A new import creates new sheet objects, so the cache follows the workbook lifetime.
  const dropdownCache = new WeakMap();
  function columnDropdown(sheet, column, firstRow, ctx) {
    if (!sheet || !column) return null;
    if (!dropdownCache.has(sheet)) dropdownCache.set(sheet, new Map());
    const entries = dropdownCache.get(sheet);
    const key = column + ':' + firstRow;
    if (!entries.has(key)) entries.set(key, readColumnDropdown(sheet, column, firstRow, ctx));
    return entries.get(key);
  }
  function readColumnDropdown(sheet, column, firstRow, ctx) {
    if (!sheet || !column) return null;
    sheet.listValidations ||= parseValidations(sheet.xml);
    const c = colNum(column);
    for (const validation of sheet.listValidations) {
      const range = validation.ranges.find((item) => item.c1 <= c && c <= item.c2 && item.r2 >= firstRow);
      if (!range) continue;
      const options = [...new Set(resolveOptions(validation.formula, { ...ctx, sheetName:sheet.name }))];
      if (options.length) return { options, range, formula:validation.formula, showErrorMessage:validation.showErrorMessage };
    }
    return null;
  }
  // 多选单元格的分隔符：沿用原表已有写法；原表有下拉时默认英文逗号（与 Excel 下拉列表一致），否则顿号。
  function detectSeparator(values, hasSourceDropdown) {
    for (const value of values) { const match = String(value).match(/[,，、;；]/); if (match) return match[0]; }
    return hasSourceDropdown ? ',' : '、';
  }
  const splitValues = (value) => String(value || '').split(/[、,，;；]/).map((item) => item.trim()).filter(Boolean);
  // 带“【维度】具体项”格式的选项按维度分组，供标签面板展示。
  function groupOptions(options) {
    const groups = [];
    for (const option of options) {
      const match = option.match(/^【([^】]+)】(.*)$/);
      const name = match ? match[1] : '';
      let group = groups.find((item) => item.name === name);
      if (!group) groups.push(group = { name, items:[] });
      group.items.push({ value:option, label:match ? (match[2].trim() || `${match[1]}（整体）`) : option });
    }
    return groups;
  }

  // ---------------------------------------------------------------- 写入
  // options.levels[i]：第 i 行的大纲级别（0 为顶层），Excel 中可按级别折叠；上级行在下级之上。
  function sheetXml(rows, widths = [], options = {}) {
    const levels = options.levels || [];
    const maxLevel = Math.min(7, Math.max(0, ...levels));
    const body = rows.map((cells, r) => `<row r="${r + 1}"${levels[r] > 0 ? ` outlineLevel="${Math.min(7, levels[r])}"` : ''}>${cells.map((value, c) => {
      const ref = `${colName(c + 1)}${r + 1}`;
      return typeof value === 'number' && Number.isFinite(value) ? `<c r="${ref}"><v>${value}</v></c>` : `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${xmlText(value)}</t></is></c>`;
    }).join('')}</row>`).join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${maxLevel ? '<sheetPr><outlinePr summaryBelow="0"/></sheetPr>' : ''}<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"${maxLevel ? ` outlineLevelRow="${maxLevel}"` : ''}/>${widths.length ? `<cols>${widths.map((width, i) => `<col min="${i + 1}" max="${i + 1}" width="${width}" customWidth="1"/>`).join('')}</cols>` : ''}<sheetData>${body}</sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`;
  }
  // 用新的工作表 XML 整体替换已有工作表（工作表名、位置不变）。原表的表格、批注等附属部件随之移除，避免引用失效。
  function replaceSheet(parts, sheetPath, xml) {
    parts[sheetPath] = fflate.strToU8(xml);
    const relsPath = sheetPath.replace(/([^/]+)$/, '_rels/$1.rels');
    if (!parts[relsPath]) return;
    const dir = sheetPath.replace(/[^/]+$/, '');
    const resolve = (target) => {
      const out = [];
      for (const part of (target.startsWith('/') ? target.slice(1) : dir + target).split('/')) part === '..' ? out.pop() : part && part !== '.' && out.push(part);
      return out.join('/');
    };
    let types = fflate.strFromU8(parts['[Content_Types].xml']);
    for (const [tag] of fflate.strFromU8(parts[relsPath]).matchAll(/<(?:[\w]+:)?Relationship\b[^>]*>/g)) {
      const type = tag.match(/\bType="([^"]+)"/)?.[1] || '', target = tag.match(/\bTarget="([^"]+)"/)?.[1];
      if (!target || /TargetMode="External"/.test(tag) || !/\/(table|comments|vmlDrawing|threadedComment|printerSettings)$/.test(type)) continue;
      const path = resolve(target);
      delete parts[path]; delete parts[path.replace(/([^/]+)$/, '_rels/$1.rels')];
      types = types.split(/(?=<)/).filter((piece) => !(/^<(?:[\w]+:)?Override\b/.test(piece) && piece.includes(`PartName="/${path}"`))).join('');
    }
    delete parts[relsPath];
    parts['[Content_Types].xml'] = fflate.strToU8(types);
  }
  // 在工作簿末尾追加工作表（可隐藏）：同步 workbook.xml、工作簿关系和内容类型，其余部件不动。返回实际使用的表名。
  function addSheets(parts, sheets) {
    const str = (path) => fflate.strFromU8(parts[path]);
    const target = str('_rels/.rels').match(/Type="[^"]*\/officeDocument"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Type="[^"]*\/officeDocument"/);
    const wbPath = (target?.[1] || target?.[2] || 'xl/workbook.xml').replace(/^\//, '');
    const relsPath = wbPath.replace(/([^/]+)$/, '_rels/$1.rels'); const dir = wbPath.replace(/[^/]+$/, '');
    let wb = str(wbPath), rels = str(relsPath), types = str('[Content_Types].xml');
    const prefix = wb.match(/<([\w]+:)?sheets[\s>]/)?.[1] || '';
    const names = new Set([...wb.matchAll(/<(?:[\w]+:)?sheet\b[^>]*\bname="([^"]*)"/g)].map((match) => unescapeXml(match[1])));
    let nextId = Math.max(0, ...[...wb.matchAll(/<(?:[\w]+:)?sheet\b[^>]*\bsheetId="(\d+)"/g)].map((match) => Number(match[1]))) + 1;
    const used = sheets.map((sheet) => {
      let name = sheet.name; for (let n = 2; names.has(name); n++) name = `${sheet.name}(${n})`;
      names.add(name);
      let n = 1, file; do file = `worksheets/fw_sheet${n++}.xml`; while (parts[dir + file]);
      let k = 1, rid; do rid = `rIdFw${k++}`; while (rels.includes(`Id="${rid}"`));
      parts[dir + file] = fflate.strToU8(sheet.xml);
      wb = wb.replace(new RegExp(`</${prefix}sheets>`), () => `<${prefix}sheet name="${xmlText(name)}" sheetId="${nextId++}"${sheet.hidden ? ' state="hidden"' : ''} r:id="${rid}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></${prefix}sheets>`);
      rels = rels.replace(/<\/((?:[\w]+:)?)Relationships>/, (whole, p) => `<${p}Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${file}"/>${whole}`);
      types = types.replace(/<\/((?:[\w]+:)?)Types>/, (whole, p) => `<${p}Override PartName="/${dir}${file}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>${whole}`);
      return name;
    });
    parts[wbPath] = fflate.strToU8(wb); parts[relsPath] = fflate.strToU8(rels); parts['[Content_Types].xml'] = fflate.strToU8(types);
    return used;
  }
  // dataValidations 在工作表 XML 中的位置有先后要求，插入到这些元素之前。
  const AFTER_VALIDATIONS = ['hyperlinks','printOptions','pageMargins','pageSetup','headerFooter','rowBreaks','colBreaks','customProperties','cellWatches','ignoredErrors','smartTags','drawing','legacyDrawing','legacyDrawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst'];
  /**
   * 导出时保证数据表的下拉：
   * 1) 原有序列下拉补齐：工作台管理的列（specs）只要从首个数据行开始就延伸到最后一行；其他列仅在覆盖到原表最后一行时延伸到新增行；
   * 2) specs 中没有下拉的列新增下拉。选项能直接写入（不超过255字且不含逗号）则写入规则，否则放到隐藏的“下拉选项”表并引用。
   * specs: [{ column, label, options, multi, rewrite }]，rewrite 为真时用 options 重新生成该列下拉
   */
  function ensureDropdowns(parts, { sheetPath, specs = [], firstRow, lastRow, lastOriginalRow }) {
    let xml = fflate.strFromU8(parts[sheetPath]);
    const prefix = xml.match(/<([\w]+:)?worksheet\b/)?.[1] || '';
    const managed = new Set(specs.map((spec) => spec.column && colNum(spec.column)).filter(Boolean));
    const extend = (sqref) => sqref.split(/\s+/).map((ref) => {
      const range = parseRange(ref);
      if (!range || range.r2 >= lastRow || range.r2 < firstRow) return ref;
      const isManaged = range.c1 === range.c2 && managed.has(range.c1) && range.r1 <= firstRow;
      if (!isManaged && range.r2 !== lastOriginalRow) return ref;
      return `${colName(range.c1)}${range.r1}:${colName(range.c2)}${lastRow}`;
    }).join(' ');
    xml = xml.replace(/(<(?:[\w]+:)?dataValidation\b[^>]*\bsqref=")([^"]*)(")/g, (whole, open, sqref, close) => open + extend(sqref) + close);
    xml = xml.replace(/(<(?:[\w]+:)?sqref>)([^<]*)(<\/(?:[\w]+:)?sqref>)/g, (whole, open, sqref, close) => open + extend(sqref) + close);
    // 需要重写的列（如原表下拉加入了自定义标签）：先把该列从原有下拉的范围中移出，再按新选项重新生成。
    const rewrite = new Set(specs.filter((spec) => spec.rewrite && spec.column).map((spec) => colNum(spec.column)));
    if (rewrite.size) {
      xml = xml.replace(/<((?:[\w]+:)?)dataValidation\b([^>]*)>([\s\S]*?)<\/\1dataValidation>/g, (whole, p, attrs, body) => {
        const sq = attrs.match(/\bsqref="([^"]*)"/);
        if (p === 'x14:' || !sq || !/\btype="list"/.test(attrs)) return whole;
        const kept = sq[1].split(/\s+/).flatMap((ref) => {
          const range = parseRange(ref); if (!range) return [ref];
          const hits = [...rewrite].filter((c) => range.c1 <= c && c <= range.c2).sort((a, b) => a - b);
          if (!hits.length) return [ref];
          const pieces = []; let start = range.c1;
          for (const c of hits) { if (c > start) pieces.push([start, c - 1]); start = c + 1; }
          if (start <= range.c2) pieces.push([start, range.c2]);
          return pieces.map(([a, b]) => `${colName(a)}${range.r1}:${colName(b)}${range.r2}`);
        });
        return kept.length ? `<${p}dataValidation${attrs.replace(sq[0], `sqref="${kept.join(' ')}"`)}>${body}</${p}dataValidation>` : '';
      });
      xml = xml.replace(new RegExp(`<${prefix}dataValidations\\b[^>]*>\\s*</${prefix}dataValidations>`), '');
    }
    const existing = parseValidations(xml);
    const covered = (column) => { const c = colNum(column); return existing.some((v) => v.ranges.some((r) => r.c1 <= c && c <= r.c2 && r.r1 <= firstRow && r.r2 >= firstRow)); };
    const todo = specs.filter((spec) => spec.column && spec.options?.length && !covered(spec.column));
    if (!todo.length) { parts[sheetPath] = fflate.strToU8(xml); return { added:[], helper:null }; }
    const inline = (spec) => !spec.options.some((option) => /[,"]/.test(option)) && spec.options.join(',').length <= INLINE_LIMIT;
    const helperSpecs = todo.filter((spec) => !inline(spec));
    let helperName = null;
    if (helperSpecs.length) {
      const height = Math.max(...helperSpecs.map((spec) => spec.options.length));
      const rows = [helperSpecs.map((spec) => spec.label)];
      for (let i = 0; i < height; i++) rows.push(helperSpecs.map((spec) => spec.options[i] ?? ''));
      helperName = addSheets(parts, [{ name:'下拉选项', xml:sheetXml(rows, helperSpecs.map(() => 40)), hidden:true }])[0];
    }
    const quoteSheet = (name) => `'${name.replace(/'/g, "''")}'`;
    const elements = todo.map((spec) => {
      const h = helperSpecs.indexOf(spec);
      const formula = h < 0 ? `"${spec.options.join(',')}"` : `${quoteSheet(helperName)}!$${colName(h + 1)}$2:$${colName(h + 1)}$${spec.options.length + 1}`;
      const prompt = spec.multi ? `可多选：在工作台中勾选，多个标签用“${spec.separator || '、'}”分隔` : '从下拉中选择';
      return `<${prefix}dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="${spec.multi ? 0 : 1}" errorStyle="${spec.multi ? 'information' : 'stop'}" promptTitle="${xmlText(spec.label).slice(0, 32)}" prompt="${prompt}" sqref="${spec.column}${firstRow}:${spec.column}${Math.max(firstRow, lastRow)}"><${prefix}formula1>${xmlText(formula)}</${prefix}formula1></${prefix}dataValidation>`;
    }).join('');
    const block = xml.match(new RegExp(`<${prefix}dataValidations\\b[^>]*>`));
    if (block) {
      xml = xml.replace(new RegExp(`</${prefix}dataValidations>`), () => elements + `</${prefix}dataValidations>`);
      xml = xml.replace(block[0], () => block[0].replace(/\bcount="\d+"/, `count="${parseValidations(xml).filter((v) => !v.x14).length}"`));
    } else {
      const wrapped = `<${prefix}dataValidations count="${todo.length}">${elements}</${prefix}dataValidations>`;
      const anchor = AFTER_VALIDATIONS.map((name) => xml.search(new RegExp(`<${prefix}${name}\\b`))).filter((index) => index >= 0).sort((a, b) => a - b)[0];
      xml = anchor !== undefined ? xml.slice(0, anchor) + wrapped + xml.slice(anchor) : xml.replace(new RegExp(`</${prefix}worksheet>`), () => wrapped + `</${prefix}worksheet>`);
    }
    parts[sheetPath] = fflate.strToU8(xml);
    return { added:todo.map((spec) => spec.column), helper:helperName };
  }

  function lastMappedColumn(sheet, state) {
    let last = 0;
    function include(address) {
      const column = String(address || '').match(/^[A-Z]+/)?.[0];
      if (column) last = Math.max(last, colNum(column));
    }
    for (const address of sheet.cells.keys()) include(address);
    for (const patch of Object.values(state.patches)) if (patch.path === sheet.path) include(patch.address);
    for (const row of state.addedRows) if (row.path === sheet.path) Object.keys(row.cells).forEach(include);
    Object.values(state.config.fields).forEach(include);
    return last;
  }

  window.FramewordsXlsx = { lastMappedColumn, colNum, colName, parseValidations, resolveOptions, columnDropdown, detectSeparator, splitValues, groupOptions, sheetXml, replaceSheet, addSheets, ensureDropdowns };
})();
