'use strict';
/* geeSheets — file import/export: .xlsx (ExcelJS), .xls/.ods (SheetJS), .csv/.tsv */
(function (GS) {
  const IO = GS.io = {};
  // Office default theme colours (ExcelJS theme index order: lt1, dk1, lt2, dk2, accent1..6, hlink, folHlink)
  const THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];
  const INDEXED = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'];
  const tint = (hex, t) => { if (!t) return hex; const n = parseInt(hex, 16); let [r, g, b] = [n >> 16 & 255, n >> 8 & 255, n & 255]; const f = (x) => Math.round(t < 0 ? x * (1 + t) : x + (255 - x) * t); [r, g, b] = [f(r), f(g), f(b)]; return [r, g, b].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase(); };
  const colorOf = (c) => {
    if (!c) return null;
    if (c.argb) { const a = c.argb.length === 8 ? c.argb.slice(2) : c.argb; return `#${a.toUpperCase()}`; }
    if (c.theme != null) return `#${tint(THEME[c.theme] || '000000', c.tint || 0)}`;
    if (c.indexed != null && c.indexed < 64) return `#${INDEXED[c.indexed]}`;
    return null;
  };
  const argb = (hex) => (hex ? { argb: `FF${hex.replace('#', '').toUpperCase().padStart(6, '0').slice(0, 6)}` } : undefined);
  const EPOCH = Date.UTC(1899, 11, 30);
  const dateToSerial = (d) => (d.getTime() - EPOCH) / 86400000;
  const BORDER_IN = (b) => (b && b.style ? { style: b.style, color: colorOf(b.color) || '#000000' } : null);

  // ------------------------------------------------------------------ .xlsx import (ExcelJS)
  // ExcelJS drops backslash escapes from number format codes (e.g. 0\ "USD", mm/\m\m) — read the originals from styles.xml
  async function rawNumFmts(buf) {
    const map = new Map();
    try { const zip = await JSZip.loadAsync(buf); const xml = await zip.file('xl/styles.xml')?.async('string'); if (!xml) return map; const dec = (s) => s.replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&apos;/g, "'").replace(/&amp;/g, '&'); for (const m of xml.matchAll(/<numFmt\b[^>]*formatCode="([^"]*)"/g)) { const code = dec(m[1]); if (code.includes('\\')) map.set(code.replace(/\\/g, ''), code); } } catch { /* not fatal */ }
    return map;
  }
  IO.readXlsx = async (buf) => {
    const fmtFix = await rawNumFmts(buf);
    const X = new ExcelJS.Workbook(); await X.xlsx.load(buf);
    const wb = GS.newWorkbook(); wb.sheets = []; const warnings = new Set();
    wb.props.title = X.title || ''; wb.props.author = X.creator || '';
    X.eachSheet((ws) => {
      const s = GS.newSheet(ws.name); wb.sheets.push(s);
      s.hidden = ws.state === 'hidden' || ws.state === 'veryHidden';
      s.tabColor = colorOf(ws.properties?.tabColor);
      if (ws.properties?.defaultRowHeight) s.rows.def = Math.round(ws.properties.defaultRowHeight * 4 / 3);
      if (ws.properties?.defaultColWidth) s.cols.def = Math.round(ws.properties.defaultColWidth * 7 + 5);
      const v = ws.views?.[0];
      if (v) { if (v.state === 'frozen') s.frozen = { rows: v.ySplit || 0, cols: v.xSplit || 0 }; if (v.showGridLines === false) s.gridlines = false; if (v.zoomScale) s.zoom = v.zoomScale; if (v.showRowColHeaders === false) s.headings = false; }
      (ws.columns || []).forEach((col, i) => { if (col.width) s.cols.set(i, Math.round(col.width * 7 + 5)); if (col.hidden) s.cols.hide(i, true); });
      ws.eachRow({ includeEmpty: true }, (row, rn) => {
        const r = rn - 1;
        if (row.height) s.rows.set(r, Math.round(row.height * 4 / 3)); if (row.hidden) s.rows.hide(r, true);
        row.eachCell({ includeEmpty: true }, (cell, cn) => {
          const c = cn - 1; const out = {}; let val = cell.value;
          if (cell.isMerged && cell.master && cell.master.address !== cell.address) val = null; // ExcelJS repeats the merge's value in covered cells
          if (val && typeof val === 'object' && !(val instanceof Date)) {
            if (val.formula || val.sharedFormula) {
              let f = val.formula;
              if (!f && val.sharedFormula) { const m = ws.getCell(val.sharedFormula); const mf = m.value?.formula; const a = GS.parseAddr(val.sharedFormula); f = mf && a ? GS.shiftFormula(mf, r - a.r, c - a.c) : null; }
              if (f) out.f = f.replace(/^=/, '').replace(/_xlfn\.|_xlws\./g, '');
              val = val.result;
              if (val && typeof val === 'object' && val.error) val = GS.ERR(val.error);
            } else if (val.richText) val = val.richText.map((x) => x.text).join('');
            else if (val.hyperlink) { out.link = val.hyperlink; val = val.text?.richText ? val.text.richText.map((x) => x.text).join('') : val.text; }
            else if (val.error) val = GS.ERR(val.error);
          }
          if (val instanceof Date) val = dateToSerial(val);
          if (val !== null && val !== undefined && !(typeof val === 'object' && !GS.isErr(val))) out.v = val;
          else if (out.f != null) out.v = null;
          const st = {};
          // built-in formats 14 and 22 mean "system short date (and time)" in Excel; ExcelJS reports them in US form
          if (cell.numFmt && cell.numFmt !== 'General') st.numFmt = cell.numFmt === 'mm-dd-yy' ? GS.locale.dateFmt : cell.numFmt === 'm/d/yy h:mm' ? `${GS.locale.dateFmt} h:mm` : fmtFix.get(cell.numFmt) || cell.numFmt;
          const f = cell.font;
          if (f) { const font = {}; if (f.name && f.name !== 'Calibri' && f.name !== 'Aptos Narrow') font.name = f.name; if (f.size && f.size !== 11) font.size = f.size; if (f.bold) font.bold = true; if (f.italic) font.italic = true; if (f.underline) font.underline = true; if (f.strike) font.strike = true; const col = colorOf(f.color); if (col && col !== '#000000') font.color = col; if (Object.keys(font).length) st.font = font; }
          const fl = cell.fill;
          if (fl && fl.type === 'pattern' && fl.pattern && fl.pattern !== 'none') { const col = colorOf(fl.fgColor) || colorOf(fl.bgColor); if (col) st.fill = col; }
          else if (fl && fl.type === 'gradient' && fl.stops?.length) st.fill = colorOf(fl.stops[0].color);
          const al = cell.alignment;
          if (al) { const a = {}; if (al.horizontal && al.horizontal !== 'general') a.h = al.horizontal === 'centerContinuous' ? 'center' : al.horizontal === 'justify' || al.horizontal === 'distributed' ? 'left' : al.horizontal === 'fill' ? 'left' : al.horizontal; if (al.vertical) a.v = al.vertical === 'middle' ? 'center' : al.vertical === 'justify' || al.vertical === 'distributed' ? 'center' : al.vertical; if (al.wrapText) a.wrap = true; if (al.indent) a.indent = al.indent; if (Object.keys(a).length) st.align = a; }
          const bd = cell.border;
          if (bd) { const b = {}; const t = BORDER_IN(bd.top), bb = BORDER_IN(bd.bottom), l = BORDER_IN(bd.left), rr = BORDER_IN(bd.right); if (t) b.t = t; if (bb) b.b = bb; if (l) b.l = l; if (rr) b.r = rr; if (Object.keys(b).length) st.border = b; }
          if (Object.keys(st).length) out.s = st;
          if (cell.note) out.note = typeof cell.note === 'string' ? cell.note : (cell.note.texts || []).map((x) => x.text).join('');
          const dv = cell.dataValidation;
          if (dv && dv.type) out.dv = dvIn(dv);
          if (Object.keys(out).length) s.cells.set(GS.key(r, c), out);
        });
      });
      // merges
      const merges = ws.model?.merges || [];
      merges.forEach((m) => { const g = GS.parseRange(m); if (g) s.merges.push(g); });
      // auto filter
      if (ws.autoFilter) { const ref = typeof ws.autoFilter === 'string' ? ws.autoFilter : ws.autoFilter.from ? `${addrOf(ws.autoFilter.from)}:${addrOf(ws.autoFilter.to)}` : null; const g = ref && GS.parseRange(ref); if (g) s.filter = { ...g, crit: {}, hiddenRows: [] }; }
      // conditional formatting
      (ws.conditionalFormattings || []).forEach((cf) => { const rs = String(cf.ref).split(/\s+/).map(GS.parseRange).filter(Boolean); (cf.rules || []).forEach((rule) => { const R = cfIn(rule, rs); if (R) s.cf.push(R); else warnings.add('Some conditional formatting rules'); }); });
      // pictures
      try {
        ws.getImages().forEach((im) => {
          const img = X.getImage(im.imageId); if (!img?.buffer) return;
          const tl = im.range.tl; const ext = im.range.ext; const br = im.range.br;
          const r0 = Math.floor(tl.nativeRow ?? tl.row ?? 0), c0 = Math.floor(tl.nativeCol ?? tl.col ?? 0);
          const anchor = { r: r0, c: c0, dx: Math.round((tl.nativeColOff || 0) / 9525), dy: Math.round((tl.nativeRowOff || 0) / 9525) };
          let w = ext?.width, h = ext?.height;
          if ((!w || !h) && br) { w = 0; for (let c = c0; c < Math.floor(br.nativeCol ?? br.col); c++) w += s.cols.size(c); w += Math.round((br.nativeColOff || 0) / 9525) - anchor.dx; h = 0; for (let r = r0; r < Math.floor(br.nativeRow ?? br.row); r++) h += s.rows.size(r); h += Math.round((br.nativeRowOff || 0) / 9525) - anchor.dy; }
          s.objects.push({ id: GS.uid('img'), type: 'image', anchor, w: Math.round(w || 200), h: Math.round(h || 150), src: GS.bufToDataUrl(img.buffer, GS.MIME[img.extension] || 'image/png') });
        });
      } catch { warnings.add('Some pictures'); }
    });
    // defined names
    try { (X.definedNames?.model || []).forEach((d) => { if (d.name && d.ranges?.[0] && !d.name.startsWith('_xlnm')) wb.names[d.name] = d.ranges[0].replace(/\$/g, '$'); }); } catch { /* none */ }
    if (!wb.sheets.length) wb.sheets.push(GS.newSheet('Sheet1'));
    wb.active = Math.max(0, wb.sheets.findIndex((x) => !x.hidden));
    if (X.views?.[0]?.activeTab != null && wb.sheets[X.views[0].activeTab] && !wb.sheets[X.views[0].activeTab].hidden) wb.active = X.views[0].activeTab;
    return { wb, warnings: [...warnings] };
  };
  const addrOf = (p) => (typeof p === 'string' ? p : GS.addr((p.row || 1) - 1, (p.column || 1) - 1));
  function dvIn(dv) {
    const out = { strict: dv.showErrorMessage !== false && dv.errorStyle !== 'information' && dv.errorStyle !== 'warning', allowBlank: dv.allowBlank !== false };
    if (dv.type === 'list') {
      out.type = 'list'; const f = String(dv.formulae?.[0] ?? '');
      if (/^".*"$/.test(f)) out.values = f.slice(1, -1).split(',').map((x) => x.trim()); else out.range = f.replace(/^=/, '');
      if (dv.showDropDown === true) out.showArrow = false; // OOXML's showDropDown=1 means *hide* the arrow
      out.chips = false; // Excel shows plain text with an arrow, not chips
    } else if (['whole', 'decimal', 'textLength', 'date', 'time'].includes(dv.type)) { out.type = dv.type === 'decimal' ? 'decimal' : dv.type; out.op = { between: 'between', notBetween: 'notBetween', equal: 'eq', notEqual: 'ne', greaterThan: 'gt', lessThan: 'lt', greaterThanOrEqual: 'ge', lessThanOrEqual: 'le' }[dv.operator || 'between']; out.values = (dv.formulae || []).map((x) => (x instanceof Date ? dateToSerial(x) : x)); }
    else if (dv.type === 'custom') { out.type = 'custom'; out.values = dv.formulae || []; out.strict = false; }
    if (dv.prompt) out.prompt = dv.prompt;
    return out;
  }
  function cfIn(rule, ranges) {
    const style = {}; const st = rule.style || {};
    const fc = colorOf(st.fill?.bgColor) || colorOf(st.fill?.fgColor); if (fc) style.fill = fc;
    if (st.font) { style.font = {}; const c = colorOf(st.font.color); if (c) style.font.color = c; if (st.font.bold) style.font.bold = true; if (st.font.italic) style.font.italic = true; }
    const ops = { greaterThan: 'gt', lessThan: 'lt', greaterThanOrEqual: 'ge', lessThanOrEqual: 'le', equal: 'eq', notEqual: 'ne', between: 'between', notBetween: 'notBetween' };
    const vals = (rule.formulae || []).map((f) => { const t = String(f).replace(/^=/, ''); return /^".*"$/.test(t) ? t.slice(1, -1) : t; });
    switch (rule.type) {
      case 'cellIs': return { ranges, type: 'cellIs', op: ops[rule.operator] || 'eq', values: vals, style };
      case 'containsText': return { ranges, type: 'text', op: { containsText: 'contains', notContains: 'notContains', beginsWith: 'begins', endsWith: 'ends' }[rule.operator] || 'contains', values: [rule.text], style };
      case 'expression': return { ranges, type: 'formula', values: vals, style };
      case 'top10': return { ranges, type: 'top10', rank: rule.rank || 10, percent: !!rule.percent, bottom: !!rule.bottom, style };
      case 'aboveAverage': return { ranges, type: 'aboveAverage', below: rule.aboveAverage === false, style };
      case 'duplicateValues': return { ranges, type: 'duplicates', style }; case 'uniqueValues': return { ranges, type: 'duplicates', unique: true, style };
      case 'containsBlanks': return { ranges, type: 'blank', style }; case 'notContainsBlanks': return { ranges, type: 'notBlank', style };
      case 'colorScale': return { ranges, type: 'colorScale', colors: (rule.color || []).map(colorOf).filter(Boolean) };
      case 'dataBar': return { ranges, type: 'dataBar', colors: [colorOf(rule.color) || '#638EC6'] };
      default: return null;
    }
  }

  // ------------------------------------------------------------------ .xlsx export (ExcelJS)
  IO.writeXlsx = async (wb = GS.wb) => {
    const X = new ExcelJS.Workbook(); X.creator = wb.props.author || 'geeSheets'; X.title = wb.props.title || ''; X.created = new Date(); X.modified = new Date();
    X.views = [{ activeTab: wb.active, firstSheet: 0, visibility: 'visible' }];
    for (const s of wb.sheets) {
      const ws = X.addWorksheet(s.name, { properties: { tabColor: s.tabColor ? argb(s.tabColor) : undefined, defaultRowHeight: s.rows.def * 0.75 }, state: s.hidden ? 'hidden' : 'visible', views: [{ state: s.frozen.rows || s.frozen.cols ? 'frozen' : 'normal', xSplit: s.frozen.cols || 0, ySplit: s.frozen.rows || 0, showGridLines: s.gridlines, zoomScale: s.zoom || 100, showRowColHeaders: s.headings }] });
      const u = GS.used(s);
      const maxC = Math.max(u.c2, ...[...s.cols.sizes.keys(), ...s.cols.hidden].filter((c) => c < 2000));
      for (let c = 0; c <= maxC; c++) { const col = ws.getColumn(c + 1); if (s.cols.sizes.has(c)) col.width = Math.max(0, (s.cols.sizes.get(c) - 5) / 7); else if (s.cols.def !== 64) col.width = (s.cols.def - 5) / 7; if (s.cols.hidden.has(c)) col.hidden = true; }
      for (const [r, h] of s.rows.sizes) ws.getRow(r + 1).height = h * 0.75;
      for (const r of s.rows.hidden) if (!s.filter?.hiddenRows?.includes(r)) ws.getRow(r + 1).hidden = true; else ws.getRow(r + 1).hidden = true;
      for (const [k, cell] of s.cells) {
        const [r, c] = k.split(':').map(Number); const xc = ws.getCell(r + 1, c + 1);
        const v = GS.isErr(cell.v) ? { error: cell.v.e } : cell.v;
        if (cell.f != null) xc.value = { formula: cell.f, result: v ?? undefined };
        else if (cell.link) xc.value = { text: v == null ? cell.link : String(GS.formatValue(v, cell.s?.numFmt)), hyperlink: cell.link };
        else if (v != null) xc.value = v;
        const st = cell.s || {};
        // the system short date is saved as Excel's built-in short date (14), so every Excel shows it in its own locale;
        // other date formats get literal dots escaped (in file format codes "." means decimal point)
        if (st.numFmt) xc.numFmt = st.numFmt === GS.locale.dateFmt ? 'mm-dd-yy' : GS.isDateFmt(st.numFmt) ? st.numFmt.replace(/(?<!\\)\.(?!0)/g, '\\.') : st.numFmt;
        const f = st.font || {}; const link = !!cell.link;
        if (Object.keys(f).length || link) xc.font = { name: f.name || 'Aptos Narrow', size: f.size || 11, bold: !!f.bold, italic: !!f.italic, underline: link || !!f.underline, strike: !!f.strike, color: argb(link && !f.color ? '#0563C1' : f.color) };
        if (st.fill) xc.fill = { type: 'pattern', pattern: 'solid', fgColor: argb(st.fill), bgColor: argb(st.fill) };
        if (st.align) xc.alignment = { horizontal: st.align.h, vertical: st.align.v === 'center' ? 'middle' : st.align.v, wrapText: !!st.align.wrap, indent: st.align.indent || undefined };
        if (st.border) { const b = {}; for (const [kk, side] of [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']]) if (st.border[kk]) b[side] = { style: st.border[kk].style, color: argb(st.border[kk].color) }; xc.border = b; }
        if (cell.note) xc.note = cell.note;
        if (cell.dv) xc.dataValidation = dvOut(cell.dv);
      }
      for (const m of s.merges) ws.mergeCells(m.r1 + 1, m.c1 + 1, m.r2 + 1, m.c2 + 1);
      if (s.filter) ws.autoFilter = GS.rangeAddr(s.filter);
      for (const rule of s.cf) { const out = cfOut(rule); if (out) ws.addConditionalFormatting({ ref: rule.ranges.map(GS.rangeAddr).join(' '), rules: [out] }); }
      for (const o of s.objects) {
        let src = o.src;
        if (o.type === 'chart') src = GS.objects?.chartPng?.(o);
        if (!src) continue;
        const m = /^data:image\/(png|jpe?g|gif);base64,/.exec(src); if (!m) continue;
        const id = X.addImage({ base64: src, extension: m[1] === 'jpg' ? 'jpeg' : m[1] });
        ws.addImage(id, { tl: { col: o.anchor.c + (o.anchor.dx || 0) / Math.max(1, s.cols.size(o.anchor.c)), row: o.anchor.r + (o.anchor.dy || 0) / Math.max(1, s.rows.size(o.anchor.r)) }, ext: { width: o.w, height: o.h } });
      }
      if (s.protected) await ws.protect('', { selectLockedCells: true, selectUnlockedCells: true });
    }
    for (const [name, def] of Object.entries(wb.names)) { try { X.definedNames.add(def.includes('!') ? def : `${GS.quoteSheet(wb.sheets[0].name)}!${def}`, name); } catch { /* skip invalid */ } }
    return fixPackage(await X.xlsx.writeBuffer());
  };
  // ExcelJS writes <drawing>/<legacyDrawing> after the sheet's <extLst> (e.g. data bars + notes), which Excel rejects:
  // the OOXML schema requires extLst to be the last child of <worksheet>.
  async function fixPackage(buf) {
    const zip = await JSZip.loadAsync(buf); let changed = false;
    for (const name of Object.keys(zip.files).filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n))) {
      let xml = await zip.file(name).async('string');
      const anchor = Math.max(xml.lastIndexOf('<pageSetup'), xml.lastIndexOf('<pageMargins'), xml.lastIndexOf('</conditionalFormatting>'), xml.lastIndexOf('</dataValidations>'), xml.lastIndexOf('</hyperlinks>'));
      const ext = xml.indexOf('<extLst>', anchor);
      const endTag = xml.lastIndexOf('</worksheet>');
      if (ext < 0 || endTag < 0) continue;
      const extEnd = xml.indexOf('</extLst>', ext) + '</extLst>'.length;
      const tail = xml.slice(extEnd, endTag);
      if (!/<(drawing|legacyDrawing|legacyDrawingHF|tableParts)\b/.test(tail)) continue;
      xml = xml.slice(0, ext) + tail + xml.slice(ext, extEnd) + xml.slice(endTag);
      zip.file(name, xml); changed = true;
    }
    return changed ? zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' }) : buf;
  }
  IO._fixPackage = fixPackage;
  function dvOut(dv) {
    const base = { allowBlank: dv.allowBlank !== false, showErrorMessage: dv.strict !== false, errorStyle: dv.strict === false ? 'warning' : 'stop', prompt: dv.prompt };
    if (dv.type === 'list') return { ...base, type: 'list', formulae: [dv.range ? dv.range : `"${(dv.values || []).join(',')}"`], showDropDown: dv.showArrow === false };
    if (dv.type === 'checkbox') return { ...base, type: 'list', formulae: ['"TRUE,FALSE"'] };
    if (['whole', 'decimal', 'textLength', 'date', 'time'].includes(dv.type)) return { ...base, type: dv.type, operator: { between: 'between', notBetween: 'notBetween', eq: 'equal', ne: 'notEqual', gt: 'greaterThan', lt: 'lessThan', ge: 'greaterThanOrEqual', le: 'lessThanOrEqual' }[dv.op || 'between'], formulae: dv.values || [] };
    if (dv.type === 'number') return { ...base, type: 'decimal', operator: 'between', formulae: dv.values || [] };
    return undefined;
  }
  function cfOut(R) {
    const style = {}; if (R.style?.fill) style.fill = { type: 'pattern', pattern: 'solid', bgColor: argb(R.style.fill) }; if (R.style?.font) style.font = { color: argb(R.style.font.color), bold: R.style.font.bold, italic: R.style.font.italic };
    const q = (v) => (v == null ? '' : Number.isFinite(+v) && v !== '' ? String(v) : `"${String(v).replace(/"/g, '""')}"`);
    switch (R.type) {
      case 'cellIs': return { type: 'cellIs', operator: { gt: 'greaterThan', lt: 'lessThan', ge: 'greaterThanOrEqual', le: 'lessThanOrEqual', eq: 'equal', ne: 'notEqual', between: 'between', notBetween: 'notBetween' }[R.op], formulae: R.values.filter((v) => v !== undefined && v !== '').map(q), style };
      case 'text': { const a = GS.addr(R.ranges[0].r1, R.ranges[0].c1); const t = String(R.values[0]).replace(/"/g, '""'); const f = { contains: `NOT(ISERROR(SEARCH("${t}",${a})))`, notContains: `ISERROR(SEARCH("${t}",${a}))`, begins: `LEFT(${a},LEN("${t}"))="${t}"`, ends: `RIGHT(${a},LEN("${t}"))="${t}"` }[R.op]; return { type: 'containsText', operator: { contains: 'containsText', notContains: 'notContains', begins: 'beginsWith', ends: 'endsWith' }[R.op], text: R.values[0], formulae: [f], style }; }
      case 'formula': return { type: 'expression', formulae: [String(R.values[0]).replace(/^=/, '')], style };
      case 'top10': return { type: 'top10', rank: R.rank, percent: R.percent, bottom: R.bottom, style };
      case 'aboveAverage': return { type: 'aboveAverage', aboveAverage: !R.below, style };
      case 'duplicates': return { type: R.unique ? 'uniqueValues' : 'duplicateValues', style };
      case 'blank': return { type: 'containsBlanks', style }; case 'notBlank': return { type: 'notContainsBlanks', style };
      case 'colorScale': return { type: 'colorScale', cfvo: R.colors.length === 3 ? [{ type: 'min' }, { type: 'percentile', value: 50 }, { type: 'max' }] : [{ type: 'min' }, { type: 'max' }], color: R.colors.map(argb) };
      case 'dataBar': return { type: 'dataBar', cfvo: [{ type: 'min' }, { type: 'max' }], color: argb(R.colors[0]) };
      default: return null;
    }
  }

  // ------------------------------------------------------------------ .xls / .ods (SheetJS)
  IO.readSheetJS = (buf) => {
    const X = XLSX.read(buf, { type: 'array', cellFormula: true, cellNF: true, cellStyles: true, cellDates: false });
    const wb = GS.newWorkbook(); wb.sheets = [];
    for (const name of X.SheetNames) {
      const ws = X.Sheets[name]; const s = GS.newSheet(name); wb.sheets.push(s);
      if (!ws['!ref']) continue;
      for (const [k, cell] of Object.entries(ws)) {
        if (k[0] === '!') continue; const a = GS.parseAddr(k); if (!a) continue;
        const out = {};
        if (cell.f) out.f = cell.f.replace(/^=/, '');
        if (cell.t === 'e') out.v = GS.ERR(cell.w || '#VALUE!'); else if (cell.t === 'd') out.v = dateToSerial(new Date(cell.v)); else if (cell.v !== undefined) out.v = cell.v;
        if (cell.z && cell.z !== 'General') out.s = { numFmt: cell.z };
        if (cell.l?.Target) out.link = cell.l.Target;
        if (cell.c?.length) out.note = cell.c.map((x) => x.t).join('\n');
        s.cells.set(GS.key(a.r, a.c), out);
      }
      (ws['!merges'] || []).forEach((m) => s.merges.push({ r1: m.s.r, c1: m.s.c, r2: m.e.r, c2: m.e.c }));
      (ws['!cols'] || []).forEach((c, i) => { if (!c) return; if (c.wpx) s.cols.set(i, c.wpx); else if (c.wch) s.cols.set(i, Math.round(c.wch * 7 + 5)); if (c.hidden) s.cols.hide(i, true); });
      (ws['!rows'] || []).forEach((r, i) => { if (!r) return; if (r.hpx) s.rows.set(i, r.hpx); if (r.hidden) s.rows.hide(i, true); });
    }
    if (!wb.sheets.length) wb.sheets.push(GS.newSheet('Sheet1'));
    return { wb, warnings: ['Cell styles from this file type are limited'] };
  };
  IO.writeSheetJS = (type, wb = GS.wb) => {
    const X = XLSX.utils.book_new();
    for (const s of wb.sheets) {
      const ws = {}; const u = GS.used(s);
      for (const [k, cell] of s.cells) {
        const [r, c] = k.split(':').map(Number); const ref = GS.addr(r, c); const v = cell.v;
        const o = GS.isErr(v) ? { t: 'e', v: 0x07, w: v.e } : typeof v === 'number' ? { t: 'n', v } : typeof v === 'boolean' ? { t: 'b', v } : v == null ? { t: 'z' } : { t: 's', v: String(v) };
        if (cell.f != null) o.f = cell.f; if (cell.s?.numFmt) o.z = cell.s.numFmt;
        if (o.t !== 'z' || o.f) ws[ref] = o;
      }
      ws['!ref'] = u.r2 >= 0 ? `A1:${GS.addr(u.r2, Math.max(0, u.c2))}` : 'A1';
      ws['!merges'] = s.merges.map((m) => ({ s: { r: m.r1, c: m.c1 }, e: { r: m.r2, c: m.c2 } }));
      ws['!cols'] = []; for (let c = 0; c <= u.c2; c++) ws['!cols'][c] = { wpx: s.cols.size(c) || 64, hidden: s.cols.hidden.has(c) };
      XLSX.utils.book_append_sheet(X, ws, s.name);
    }
    return XLSX.write(X, { bookType: type, type: 'array' });
  };

  // ------------------------------------------------------------------ CSV / TSV
  IO.readCsv = (buf, name) => {
    let text = new TextDecoder('utf-8').decode(buf);
    if (text.includes('�')) text = new TextDecoder('windows-1254').decode(buf); // Turkish ANSI fallback
    text = text.replace(/^﻿/, '');
    const first = text.slice(0, 5000).split(/\r?\n/)[0] || '';
    const counts = { '\t': (first.match(/\t/g) || []).length, ';': (first.match(/;/g) || []).length, ',': (first.match(/,/g) || []).length };
    const delim = /\.tsv$/i.test(name) ? '\t' : Object.entries(counts).sort((a, b) => b[1] - a[1])[0][1] ? Object.entries(counts).sort((a, b) => b[1] - a[1])[0][0] : ',';
    const rows = []; let row = []; let cur = ''; let q = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) { if (ch === '"' && text[i + 1] === '"') { cur += '"'; i++; } else if (ch === '"') q = false; else cur += ch; continue; }
      if (ch === '"') q = true; else if (ch === delim) { row.push(cur); cur = ''; } else if (ch === '\n' || ch === '\r') { if (ch === '\r' && text[i + 1] === '\n') i++; row.push(cur); rows.push(row); row = []; cur = ''; } else cur += ch;
    }
    if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
    const wb = GS.newWorkbook(); const s = wb.sheets[0]; s.name = (name || 'Sheet1').replace(/\.[^.]+$/, '').slice(0, 31) || 'Sheet1';
    const decimalComma = delim === ';';
    rows.forEach((r, ri) => r.forEach((t, ci) => {
      if (t === '') return;
      let txt = t; if (decimalComma && /^-?\d{1,3}(\.\d{3})*(,\d+)?$|^-?\d+,\d+$/.test(txt)) txt = txt.replace(/\./g, '').replace(',', '.');
      const inp = txt.startsWith('=') ? { f: txt.slice(1) } : GS.parseInput(txt);
      const cell = inp.f ? { f: inp.f, v: null } : { v: inp.v }; if (inp.fmt) cell.s = { numFmt: inp.fmt };
      s.cells.set(GS.key(ri, ci), cell);
    }));
    return { wb, warnings: [], delim };
  };
  IO.writeCsv = (s = GS.sheet(), delim = ',') => {
    const u = GS.used(s); const lines = [];
    for (let r = 0; r <= u.r2; r++) { const row = []; for (let c = 0; c <= u.c2; c++) { const cell = GS.getCell(s, r, c); let t = GS.formatValue(cell?.v, cell?.s?.numFmt); if (new RegExp(`[${delim === '\t' ? '\\t' : delim}"\\n\\r]`).test(t)) t = `"${t.replace(/"/g, '""')}"`; row.push(t); } lines.push(row.join(delim)); }
    return new TextEncoder().encode(`﻿${lines.join('\r\n')}\r\n`);
  };
  IO.writeHtml = (s = GS.sheet()) => {
    const u = GS.used(s); const rows = [];
    for (let r = 0; r <= u.r2; r++) { if (s.rows.size(r) === 0) continue; const cells = []; for (let c = 0; c <= u.c2; c++) { if (s.cols.size(c) === 0) continue; const m = GS.mergeAt(s, r, c); if (m && (m.r1 !== r || m.c1 !== c)) continue; const cell = GS.getCell(s, r, c); const st = cell?.s || {}; const css = [st.fill && `background:${st.fill}`, st.font?.bold && 'font-weight:bold', st.font?.italic && 'font-style:italic', st.font?.color && `color:${st.font.color}`, st.font?.size && `font-size:${st.font.size}pt`, `text-align:${st.align?.h || (typeof cell?.v === 'number' ? 'right' : 'left')}`, `width:${s.cols.size(c)}px`].filter(Boolean).join(';'); cells.push(`<td${m ? ` rowspan="${m.r2 - m.r1 + 1}" colspan="${m.c2 - m.c1 + 1}"` : ''} style="${css}">${GS.esc(GS.formatValue(cell?.v, st.numFmt))}</td>`); } rows.push(`<tr style="height:${s.rows.size(r)}px">${cells.join('')}</tr>`); }
    return `<!doctype html><html><head><meta charset="utf-8"><title>${GS.esc(s.name)}</title><style>body{font-family:'Aptos Narrow',Calibri,Arial,sans-serif;font-size:11pt}table{border-collapse:collapse}td{border:1px solid #d4d4d4;padding:2px 4px;white-space:nowrap}</style></head><body><table>${rows.join('')}</table></body></html>`;
  };

  // ------------------------------------------------------------------ dispatch
  IO.read = async (buf, name) => {
    const ext = (name.split('.').pop() || '').toLowerCase();
    if (ext === 'csv' || ext === 'tsv' || ext === 'txt') return IO.readCsv(buf, name);
    const head = new Uint8Array(buf.slice(0, 4));
    const isZip = head[0] === 0x50 && head[1] === 0x4b;
    if ((ext === 'xlsx' || ext === 'xlsm') && isZip) { try { return await IO.readXlsx(buf); } catch (e) { console.warn('ExcelJS failed, falling back', e); return IO.readSheetJS(buf); } }
    return IO.readSheetJS(buf);
  };
})(window.GS);
