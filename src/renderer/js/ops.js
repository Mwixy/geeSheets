'use strict';
/* geeSheets — editing operations on the selection */
(function (GS) {
  const O = GS.ops = {};
  const G = () => GS.grid;
  const sh = () => GS.sheet();
  const sel = () => GS.norm(sh().sel);
  const ranges = () => G().selRanges();
  const clampUsed = (s, g) => { const u = GS.used(s); return { r1: g.r1, c1: g.c1, r2: Math.min(g.r2, Math.max(u.r2, g.r1)), c2: Math.min(g.c2, Math.max(u.c2, g.c1)) }; };
  const each = (g, fn) => { for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) fn(r, c); };
  const recalc = (cells) => { GS.calc.changed(cells); };
  const guard = () => { if (sh().protected) { GS.toast('This sheet is protected. Unprotect it on the Review tab to make changes.'); return false; } return true; };

  // ------------------------------------------------------------------ values
  O.enterValue = (s, r, c, text) => {
    if (s.protected) { GS.toast('This sheet is protected.'); return; }
    const cell = GS.getCell(s, r, c);
    if (cell?.dv && cell.dv.strict !== false && text !== '' && !text.startsWith('=') && !O.validate(s, cell.dv, text)) {
      GS.dialog('geeSheets', `<p>This value doesn't match the data validation restrictions defined for this cell.</p>${cell.dv.type === 'list' ? `<p class="muted">Allowed: ${GS.esc(O.listValues(s, cell.dv).slice(0, 12).join(', '))}</p>` : ''}`, [{ label: 'Retry', primary: true }]);
      return;
    }
    GS.tx('Typing', () => {
      if (text.startsWith('=') && text.length > 1) {
        let f = text.slice(1).trim();
        const opens = (f.match(/\(/g) || []).length - (f.match(/\)/g) || []).length; if (opens > 0) f += ')'.repeat(opens); // like Excel, close parentheses
        f = f.replace(/\b([a-z][a-z0-9.]*)\s*\(/gi, (m, n) => `${n.toUpperCase()}(`);
        const patch = { f, v: null };
        // first formula referencing a date/percent cell inherits its format (Excel-like nicety)
        if (!cell?.s?.numFmt) { const ref = /^([A-Z]{1,3}\d+)$/.exec(f); const a = ref && GS.parseAddr(ref[1]); const src = a && GS.getCell(s, a.r, a.c); if (src?.s?.numFmt && GS.isDateFmt(src.s.numFmt)) patch.s = GS.mergeStyle(cell?.s, { numFmt: src.s.numFmt }); }
        GS.setCell(s, r, c, patch);
      } else {
        const inp = (cell?.s?.numFmt === '@') ? { v: text } : GS.parseInput(text);
        const patch = { v: inp.v, f: null };
        if (inp.fmt && (!cell?.s?.numFmt || cell.s.numFmt === 'General')) patch.s = GS.mergeStyle(cell?.s, { numFmt: inp.fmt });
        if (typeof inp.v === 'string' && /^(https?:\/\/|www\.)\S+$/i.test(inp.v)) patch.link = inp.v.startsWith('www.') ? `https://${inp.v}` : inp.v;
        if (text.includes('\n') && !cell?.s?.align?.wrap) patch.s = GS.mergeStyle(patch.s || cell?.s, { align: { wrap: true } });
        GS.setCell(s, r, c, patch);
      }
    });
    recalc([{ sh: s, r, c }]);
    if (text.includes('\n')) O.autofitRows([r], true);
    G().render();
  };
  O.validate = (s, dv, text) => {
    if (dv.type === 'list') return O.listValues(s, dv).some((v) => String(v).toLowerCase() === String(text).toLowerCase());
    if (dv.type === 'number' || dv.type === 'decimal' || dv.type === 'whole') { const n = Number(String(text).replace(',', '.')); if (!Number.isFinite(n) || (dv.type === 'whole' && !Number.isInteger(n))) return false; const a = +dv.values?.[0], b = +dv.values?.[1]; return { between: n >= a && n <= b, gt: n > a, lt: n < a, ge: n >= a, le: n <= a, eq: n === a, ne: n !== a }[dv.op || 'between'] ?? true; }
    if (dv.type === 'textLength') { const n = String(text).length; const a = +dv.values?.[0], b = +dv.values?.[1]; return { between: n >= a && n <= b, lt: n < a, le: n <= a, gt: n > a, ge: n >= a, eq: n === a }[dv.op || 'between'] ?? true; }
    return true;
  };
  O.listValues = (s, dv) => {
    if (dv.range) { const m = /^(?:'?(.+?)'?!)?(.+)$/.exec(dv.range.replace(/^=/, '')); const src = m[1] ? GS.sheetByName(m[1]) || s : s; const g = GS.parseRange(m[2]); if (!g) return []; const out = []; const gg = clampUsed(src, g); each(gg, (r, c) => { const v = GS.getCell(src, r, c)?.v; if (v != null && v !== '') out.push(GS.formatValue(v, GS.getCell(src, r, c)?.s?.numFmt)); }); return [...new Set(out)]; }
    return dv.values || [];
  };
  O.toggleCheckbox = (r, c) => { const s = sh(); if (!guard()) return; const cell = GS.getCell(s, r, c); const on = !(cell?.v === true); GS.tx('Checkbox', () => GS.setCell(s, r, c, { v: on })); recalc([{ sh: s, r, c }]); G().render(); };
  O.fillSelectionWith = (text) => { const s = sh(); const g = sel(); const base = { r: s.sel.ar, c: s.sel.ac }; GS.tx('Fill', () => { each(clampUsed(s, g).r2 < g.r1 ? g : g, (r, c) => { if (text.startsWith('=')) GS.setCell(s, r, c, { f: GS.shiftFormula(text.slice(1), r - base.r, c - base.c), v: null }); else { const inp = GS.parseInput(text); GS.setCell(s, r, c, { v: inp.v }); } }); }); const cells = []; each(g, (r, c) => cells.push({ sh: s, r, c })); recalc(cells); G().render(); };
  O.clear = (what = 'contents') => {
    const s = sh(); if (!guard()) return; const cells = [];
    GS.tx('Clear', () => {
      for (const g0 of ranges()) {
        const g = clampUsed(s, g0);
        each(g, (r, c) => {
          const cell = GS.getCell(s, r, c); if (!cell) return;
          if (what === 'contents') { if (cell.v != null || cell.f != null) { GS.setCell(s, r, c, { v: null, f: null, link: null }); cells.push({ sh: s, r, c }); } }
          else if (what === 'formats') GS.setCell(s, r, c, { s: null });
          else if (what === 'notes') GS.setCell(s, r, c, { note: null });
          else if (what === 'links') GS.setCell(s, r, c, { link: null });
          else if (what === 'all') { GS.setCell(s, r, c, { v: null, f: null, s: null, note: null, link: null, dv: null }); cells.push({ sh: s, r, c }); }
        });
        if (what === 'all' || what === 'formats') GS.structural(s, () => { s.merges = s.merges.filter((m) => !(m.r1 >= g.r1 && m.r2 <= g.r2 && m.c1 >= g.c1 && m.c2 <= g.c2)); }, { t: 'merges' });
      }
    });
    recalc(cells); G().render();
  };

  // ------------------------------------------------------------------ formatting
  O.style = (patch, label = 'Format') => {
    const s = sh(); if (!guard()) return;
    GS.tx(label, () => {
      for (const g0 of ranges()) {
        const full = g0.r1 === 0 && g0.r2 >= GS.MAX_ROWS - 1 || g0.c1 === 0 && g0.c2 >= GS.MAX_COLS - 1;
        const g = full ? (() => { const u = GS.used(s); return { r1: g0.r1, c1: g0.c1, r2: Math.min(g0.r2, Math.max(u.r2, g0.r1) + (g0.r1 === 0 && g0.r2 >= GS.MAX_ROWS - 1 ? 0 : 0)), c2: Math.min(g0.c2, Math.max(u.c2, g0.c1)) }; })() : g0;
        each(g, (r, c) => { const cell = GS.getCell(s, r, c); const ns = GS.mergeStyle(cell?.s, typeof patch === 'function' ? patch(cell?.s || {}, r, c) : patch); GS.setCell(s, r, c, { s: ns }); });
      }
    });
    G().render(); GS.onSelection?.();
  };
  const activeStyle = () => GS.getCell(sh(), sh().sel.ar, sh().sel.ac)?.s || {};
  O.activeStyle = activeStyle;
  O.toggleFont = (k) => { const on = !activeStyle().font?.[k]; O.style({ font: { [k]: on || null } }, { bold: 'Bold', italic: 'Italic', underline: 'Underline', strike: 'Strikethrough' }[k]); };
  O.setFont = (patch) => O.style({ font: patch }, 'Font');
  O.growFont = (d) => { const cur = activeStyle().font?.size || 11; const list = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72]; const i = list.findIndex((x) => x >= cur); const n = d > 0 ? list[Math.min(list.length - 1, list[i] === cur ? i + 1 : i)] : list[Math.max(0, (i < 0 ? list.length : i) - 1)]; O.style({ font: { size: n } }, 'Font Size'); };
  O.setFill = (color) => O.style({ fill: color }, 'Fill Color');
  O.align = (patch) => O.style({ align: patch }, 'Alignment');
  O.numFmt = (fmt) => O.style({ numFmt: fmt === 'General' ? null : fmt }, 'Number Format');
  O.decimals = (d) => {
    const st = activeStyle(); const v = GS.getCell(sh(), sh().sel.ar, sh().sel.ac)?.v;
    let f = st.numFmt && st.numFmt !== 'General' ? st.numFmt : (typeof v === 'number' ? (String(GS.generalNumber(v)).split('.')[1] ? `0.${'0'.repeat(String(GS.generalNumber(v)).split('.')[1].length)}` : '0') : '0');
    if (d > 0) f = /\.0+/.test(f) ? f.replace(/\.(0+)/g, '.$10') : f.replace(/(0)(?!.*0)/, '$1.0');
    else f = f.replace(/\.(0+)/g, (m, z) => (z.length > 1 ? `.${z.slice(1)}` : ''));
    O.numFmt(f);
  };
  O.indent = (d) => O.style((st) => ({ align: { indent: Math.max(0, (st.align?.indent || 0) + d) || null, h: st.align?.h === 'center' ? 'left' : st.align?.h } }), 'Indent');
  O.borders = (kind, style = 'thin', color = '#000000') => {
    const s = sh(); if (!guard()) return; const b = { style, color };
    GS.tx('Borders', () => {
      for (const g0 of ranges()) {
        const g = clampUsed(s, g0).r2 < g0.r1 ? g0 : g0;
        each(g, (r, c) => {
          const cell = GS.getCell(s, r, c); const cur = { ...(cell?.s?.border || {}) };
          const top = r === g.r1, bottom = r === g.r2, left = c === g.c1, right = c === g.c2;
          switch (kind) {
            case 'none': ['t', 'b', 'l', 'r'].forEach((k) => delete cur[k]); break;
            case 'all': Object.assign(cur, { t: b, b, l: b, r: b }); break;
            case 'outside': if (top) cur.t = b; if (bottom) cur.b = b; if (left) cur.l = b; if (right) cur.r = b; break;
            case 'thickOutside': { const t = { style: 'medium', color }; if (top) cur.t = t; if (bottom) cur.b = t; if (left) cur.l = t; if (right) cur.r = t; break; }
            case 'inside': if (!bottom) cur.b = b; if (!right) cur.r = b; if (!top) cur.t = b; if (!left) cur.l = b; break;
            case 'bottom': if (bottom) cur.b = b; break; case 'top': if (top) cur.t = b; break; case 'left': if (left) cur.l = b; break; case 'right': if (right) cur.r = b; break;
            case 'doubleBottom': if (bottom) cur.b = { style: 'double', color }; break;
            case 'thickBottom': if (bottom) cur.b = { style: 'medium', color }; break;
            case 'topBottom': if (top) cur.t = b; if (bottom) cur.b = b; break;
            case 'topDoubleBottom': if (top) cur.t = b; if (bottom) cur.b = { style: 'double', color }; break;
            default: break;
          }
          GS.setCell(s, r, c, { s: GS.mergeStyle(cell?.s, { border: Object.keys(cur).length ? cur : null }) });
        });
      }
    });
    G().render();
  };
  O.toggleWrap = () => O.align({ wrap: !activeStyle().align?.wrap || null });
  O.merge = (kind = 'center') => {
    const s = sh(); if (!guard()) return; const g = sel();
    const existing = s.merges.filter((m) => m.r2 >= g.r1 && m.r1 <= g.r2 && m.c2 >= g.c1 && m.c1 <= g.c2);
    if (kind === 'unmerge' || (kind === 'center' && existing.length && existing.some((m) => m.r1 === g.r1 && m.c1 === g.c1 && m.r2 === g.r2 && m.c2 === g.c2))) {
      GS.tx('Unmerge', () => GS.structural(s, () => { s.merges = s.merges.filter((m) => !existing.includes(m)); }, { t: 'unmerge', g }));
      G().render(); return;
    }
    if (g.r1 === g.r2 && g.c1 === g.c2) return;
    let lost = 0; each(clampUsed(s, g), (r, c) => { if ((r !== g.r1 || c !== g.c1) && !GS.isEmpty(GS.getCell(s, r, c))) lost++; });
    const go = () => GS.tx('Merge', () => {
      GS.structural(s, () => {
        s.merges = s.merges.filter((m) => !existing.includes(m));
        if (kind === 'across') for (let r = g.r1; r <= g.r2; r++) s.merges.push({ r1: r, c1: g.c1, r2: r, c2: g.c2 }); else s.merges.push({ ...g });
      }, { t: 'merge', g, kind });
      each(clampUsed(s, g), (r, c) => { if (kind === 'across' ? c !== g.c1 : (r !== g.r1 || c !== g.c1)) { const cell = GS.getCell(s, r, c); if (cell && (cell.v != null || cell.f != null)) GS.setCell(s, r, c, { v: null, f: null }); } });
      if (kind === 'center') GS.setCell(s, g.r1, g.c1, { s: GS.mergeStyle(GS.getCell(s, g.r1, g.c1)?.s, { align: { h: 'center', v: 'center' } }) });
    });
    if (lost) GS.confirm('Merge Cells', 'Merging cells only keeps the upper-left value and discards other values.').then((ok) => { if (ok) { go(); G().render(); } });
    else { go(); G().render(); }
  };
  O.formatPainter = (sticky) => {
    const s = sh(); const g = sel(); const styles = []; for (let r = g.r1; r <= g.r2; r++) { const row = []; for (let c = g.c1; c <= g.c2; c++) row.push(GS.getCell(s, r, c)?.s || null); styles.push(row); }
    GS.painter = { styles, sticky }; GS.toast('Select the cells to apply the formatting to. Press Esc to cancel.'); GS.ribbon?.update();
  };
  O.applyPainter = () => {
    const p = GS.painter; if (!p) return; const s = sh(); const g = sel();
    GS.tx('Format Painter', () => each(g, (r, c) => { const st = p.styles[(r - g.r1) % p.styles.length][(c - g.c1) % p.styles[0].length]; GS.setCell(s, r, c, { s: st ? GS.cloneStyle(st) : null }); }));
    if (!p.sticky) GS.painter = null; GS.ribbon?.update(); G().render();
  };
  O.cellStyle = (st) => O.style(() => st.patch, 'Cell Style');

  // ------------------------------------------------------------------ rows & columns
  const shiftAll = (s, axis, at, n) => {
    // move cells in this sheet
    const moved = new Map();
    for (const [k, cell] of s.cells) {
      let [r, c] = k.split(':').map(Number);
      const idx = axis === 'r' ? r : c;
      if (n < 0 && idx >= at && idx < at - n) continue;
      if (idx >= at) { if (axis === 'r') r += n; else c += n; }
      moved.set(GS.key(r, c), cell);
    }
    s.cells = moved;
    (axis === 'r' ? s.rows : s.cols).shift(at, n);
    const fixG = (g) => { const k1 = axis === 'r' ? 'r1' : 'c1', k2 = axis === 'r' ? 'r2' : 'c2'; const out = { ...g }; if (n > 0) { if (out[k1] >= at) out[k1] += n; if (out[k2] >= at) out[k2] += n; } else { const d = -n; if (out[k1] >= at + d) out[k1] -= d; else if (out[k1] >= at) out[k1] = at; if (out[k2] >= at + d) out[k2] -= d; else if (out[k2] >= at) out[k2] = at - 1; if (out[k2] < out[k1]) return null; } return out; };
    s.merges = s.merges.map(fixG).filter((m) => m && (m.r2 > m.r1 || m.c2 > m.c1));
    s.cf.forEach((rule) => { rule.ranges = rule.ranges.map(fixG).filter(Boolean); }); s.cf = s.cf.filter((r) => r.ranges.length);
    if (s.filter) { const f = fixG(s.filter); s.filter = f ? { ...s.filter, ...f } : null; }
    s.objects.forEach((o) => { if (o.anchor) { const k = axis === 'r' ? 'r' : 'c'; if (o.anchor[k] >= at) o.anchor[k] = Math.max(at, o.anchor[k] + n); } });
  };
  const fixFormulas = (target, axis, at, n) => {
    for (const s of GS.wb.sheets) {
      let touched = false;
      for (const [, cell] of s.cells) if (cell.f != null) { const nf = GS.adjustRefs(cell.f, target.name, s.name, axis, at, n); if (nf !== cell.f) { touched = true; } }
      if (!touched) continue;
      GS.structural(s, () => { for (const [, cell] of s.cells) if (cell.f != null) cell.f = GS.adjustRefs(cell.f, target.name, s.name, axis, at, n); });
    }
    for (const [nm, def] of Object.entries(GS.wb.names)) GS.wb.names[nm] = GS.adjustRefs(def.replace(/^=/, ''), target.name, target.name, axis, at, n);
  };
  O.insertRows = (at, n) => { const s = sh(); if (!guard()) return; GS.tx('Insert Rows', () => { GS.structural(s, () => shiftAll(s, 'r', at, n), { t: 'insertDim', axis: 'r', at, n }); fixFormulas(s, 'r', at, n); }); GS.calc.rebuild({ keepRemote: true }); G().render(); };
  O.deleteRows = (at, n) => { const s = sh(); if (!guard()) return; GS.tx('Delete Rows', () => { fixFormulas(s, 'r', at, -n); GS.structural(s, () => shiftAll(s, 'r', at, -n), { t: 'deleteDim', axis: 'r', at, n }); }); GS.calc.rebuild({ keepRemote: true }); GS.calc.recalcAll(); G().render(); };
  O.insertCols = (at, n) => { const s = sh(); if (!guard()) return; GS.tx('Insert Columns', () => { GS.structural(s, () => shiftAll(s, 'c', at, n), { t: 'insertDim', axis: 'c', at, n }); fixFormulas(s, 'c', at, n); }); GS.calc.rebuild({ keepRemote: true }); G().render(); };
  O.deleteCols = (at, n) => { const s = sh(); if (!guard()) return; GS.tx('Delete Columns', () => { fixFormulas(s, 'c', at, -n); GS.structural(s, () => shiftAll(s, 'c', at, -n), { t: 'deleteDim', axis: 'c', at, n }); }); GS.calc.rebuild({ keepRemote: true }); GS.calc.recalcAll(); G().render(); };
  const isFullRows = (g) => g.c1 === 0 && g.c2 >= GS.MAX_COLS - 1; const isFullCols = (g) => g.r1 === 0 && g.r2 >= GS.MAX_ROWS - 1;
  O.insert = (what) => { const g = sel(); if (what === 'rows' || (!what && isFullRows(g))) O.insertRows(g.r1, g.r2 - g.r1 + 1); else if (what === 'cols' || (!what && isFullCols(g))) O.insertCols(g.c1, g.c2 - g.c1 + 1); else O.insertCellsDialog(); };
  O.remove = (what) => { const g = sel(); if (what === 'rows' || (!what && isFullRows(g))) O.deleteRows(g.r1, g.r2 - g.r1 + 1); else if (what === 'cols' || (!what && isFullCols(g))) O.deleteCols(g.c1, g.c2 - g.c1 + 1); else O.deleteCellsDialog(); };
  O.insertCellsDialog = async () => {
    const g = sel(); if (isFullRows(g)) return O.insert('rows'); if (isFullCols(g)) return O.insert('cols');
    const r = await GS.dialog('Insert', ['right|Shift cells right', 'down|Shift cells down', 'row|Entire row', 'col|Entire column'].map((x, i) => { const [v, l] = x.split('|'); return `<label class="rad"><input type="radio" name="ins" value="${v}" ${i === 1 ? 'checked' : ''}> ${l}</label>`; }).join(''), [{ label: 'OK', primary: true, run: (sc) => sc.querySelector('input[name=ins]:checked').value }, { label: 'Cancel', value: null }], { width: 300 });
    if (!r) return;
    if (r === 'row') O.insertRows(g.r1, g.r2 - g.r1 + 1); else if (r === 'col') O.insertCols(g.c1, g.c2 - g.c1 + 1); else shiftCells(g, r === 'right' ? 'c' : 'r', 1);
  };
  O.deleteCellsDialog = async () => {
    const g = sel(); if (isFullRows(g)) return O.remove('rows'); if (isFullCols(g)) return O.remove('cols');
    const r = await GS.dialog('Delete', ['left|Shift cells left', 'up|Shift cells up', 'row|Entire row', 'col|Entire column'].map((x, i) => { const [v, l] = x.split('|'); return `<label class="rad"><input type="radio" name="del" value="${v}" ${i === 1 ? 'checked' : ''}> ${l}</label>`; }).join(''), [{ label: 'OK', primary: true, run: (sc) => sc.querySelector('input[name=del]:checked').value }, { label: 'Cancel', value: null }], { width: 300 });
    if (!r) return;
    if (r === 'row') O.deleteRows(g.r1, g.r2 - g.r1 + 1); else if (r === 'col') O.deleteCols(g.c1, g.c2 - g.c1 + 1); else shiftCells(g, r === 'left' ? 'c' : 'r', -1);
  };
  function shiftCells(g, axis, dir) { // insert/delete cells within the selection's rows/cols only
    const s = sh(); const u = GS.used(s);
    GS.tx(dir > 0 ? 'Insert Cells' : 'Delete Cells', () => GS.structural(s, () => {
      const n = axis === 'c' ? g.c2 - g.c1 + 1 : g.r2 - g.r1 + 1; const moved = new Map();
      for (const [k, cell] of s.cells) {
        let [r, c] = k.split(':').map(Number);
        const inBand = axis === 'c' ? r >= g.r1 && r <= g.r2 : c >= g.c1 && c <= g.c2;
        const idx = axis === 'c' ? c : r; const start = axis === 'c' ? g.c1 : g.r1;
        if (inBand && idx >= start) { if (dir < 0 && idx < start + n) continue; if (axis === 'c') c += dir * n; else r += dir * n; }
        moved.set(GS.key(r, c), cell);
      }
      s.cells = moved; void u;
    }, { t: 'shiftCells', g, axis, dir }));
    GS.calc.rebuild({ keepRemote: true }); GS.calc.recalcAll(); G().render();
  }
  O.setColWidth = (cols, w) => { const s = sh(); GS.tx('Column Width', () => GS.structural(s, () => cols.forEach((c) => s.cols.set(c, w)), { t: 'dimSize', axis: 'c', list: cols, px: w })); G().render(); };
  O.setRowHeight = (rows, h) => { const s = sh(); GS.tx('Row Height', () => GS.structural(s, () => rows.forEach((r) => s.rows.set(r, h)), { t: 'dimSize', axis: 'r', list: rows, px: h })); G().render(); };
  O.hide = (axis, on) => {
    const s = sh(); const g = sel(); const list = []; if (axis === 'r') for (let r = g.r1; r <= g.r2; r++) list.push(r); else for (let c = g.c1; c <= g.c2; c++) list.push(c);
    const ax = axis === 'r' ? s.rows : s.cols;
    if (!on && list.length === 1) { const i = list[0]; for (let j = i - 1; j >= 0 && ax.hidden.has(j); j--) list.push(j); for (let j = i + 1; ax.hidden.has(j); j++) list.push(j); }
    GS.tx(on ? 'Hide' : 'Unhide', () => GS.structural(s, () => list.forEach((i) => ax.hide(i, on)), { t: 'dimHide', axis, list, on }));
    G().render();
  };
  O.autofitCols = (cols, silent) => {
    const s = sh(); const u = GS.used(s); const widths = {};
    for (const c of cols) {
      let w = 0;
      for (let r = 0; r <= u.r2; r++) { const cell = GS.getCell(s, r, c); if (!cell || GS.mergeAt(s, r, c)) continue; const t = GS.calc.showFormulas && cell.f ? `=${cell.f}` : GS.formatValue(cell.v, cell.s?.numFmt); if (!t) continue; const font = G().fontOf(cell.s, 1); const cv = O._mctx || (O._mctx = document.createElement('canvas').getContext('2d')); cv.font = font; const lines = cell.s?.align?.wrap ? [t] : t.split('\n'); for (const ln of lines) w = Math.max(w, cv.measureText(ln).width + 12 + (cell.dv?.type === 'list' ? 30 : 0)); }
      widths[c] = w ? Math.min(Math.ceil(w), 600) : 64;
    }
    if (silent) { Object.entries(widths).forEach(([c, w]) => s.cols.set(+c, w)); return; }
    GS.tx('AutoFit Column Width', () => GS.structural(s, () => Object.entries(widths).forEach(([c, w]) => s.cols.set(+c, w)), { t: 'dimSize', axis: 'c', list: cols, px: null, each: widths }));
    G().render();
  };
  O.autofitRows = (rows, silent) => {
    const s = sh(); const u = GS.used(s); const heights = {}; const cv = O._mctx || (O._mctx = document.createElement('canvas').getContext('2d'));
    for (const r of rows) {
      let h = 20;
      for (let c = 0; c <= u.c2; c++) {
        const cell = GS.getCell(s, r, c); if (!cell) continue; const size = (cell.s?.font?.size || 11) * 1.333; let lines = 1;
        const t = GS.formatValue(cell.v, cell.s?.numFmt);
        if (cell.s?.align?.wrap && t) { cv.font = G().fontOf(cell.s, 1); const w = s.cols.size(c) - 6; let n = 0; for (const para of t.split('\n')) { let line = ''; let cnt = 1; for (const wd of para.split(/(\s+)/)) { if (cv.measureText(line + wd).width > w && line.trim()) { cnt++; line = wd.trimStart(); } else line += wd; } n += cnt; } lines = n; }
        else if (t.includes('\n')) lines = t.split('\n').length;
        h = Math.max(h, Math.ceil(lines * size * 1.2 + 6));
      }
      heights[r] = h;
    }
    if (silent) { Object.entries(heights).forEach(([r, h]) => s.rows.set(+r, h)); G().render(); return; }
    GS.tx('AutoFit Row Height', () => GS.structural(s, () => Object.entries(heights).forEach(([r, h]) => s.rows.set(+r, h)), { t: 'dimSize', axis: 'r', list: rows, px: null, each: heights }));
    G().render();
  };
  O.sizeDialog = async (axis) => {
    const s = sh(); const g = sel(); const cur = axis === 'c' ? s.cols.size(s.sel.ac) : s.rows.size(s.sel.ar);
    const val = await GS.prompt(axis === 'c' ? 'Column Width' : 'Row Height', axis === 'c' ? 'Column width (pixels):' : 'Row height (pixels):', String(Math.round(cur)));
    if (val == null || !Number.isFinite(+val)) return;
    const list = []; if (axis === 'c') for (let c = g.c1; c <= Math.min(g.c2, g.c1 + 500); c++) list.push(c); else for (let r = g.r1; r <= Math.min(g.r2, g.r1 + 5000); r++) list.push(r);
    if (axis === 'c') O.setColWidth(list, +val); else O.setRowHeight(list, +val);
  };

  // ------------------------------------------------------------------ fill (drag handle, Ctrl+D / Ctrl+R)
  const LISTS = [['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'], ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'], ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'], ['Pzt', 'Sal', 'Çar', 'Per', 'Cum', 'Cmt', 'Paz'], ['Pazartesi', 'Salı', 'Çarşamba', 'Perşembe', 'Cuma', 'Cumartesi', 'Pazar'], ['Oca', 'Şub', 'Mar', 'Nis', 'May', 'Haz', 'Tem', 'Ağu', 'Eyl', 'Eki', 'Kas', 'Ara'], ['Ocak', 'Şubat', 'Mart', 'Nisan', 'Mayıs', 'Haziran', 'Temmuz', 'Ağustos', 'Eylül', 'Ekim', 'Kasım', 'Aralık'], ['Q1', 'Q2', 'Q3', 'Q4']];
  function seriesFor(vals) { // returns fn(i) giving the value at offset i (0 = first source)
    const n = vals.length; const nums = vals.map((x) => x?.v);
    if (vals.every((x) => x && x.f == null && typeof x.v === 'number')) {
      if (n === 1) { const isDate = GS.isDateFmt(vals[0].s?.numFmt); return (i) => (isDate ? nums[0] + i : nums[0]); }
      const step = (nums[n - 1] - nums[0]) / (n - 1); return (i) => nums[0] + step * i;
    }
    if (vals.every((x) => x && x.f == null && typeof x.v === 'string')) {
      for (const L of LISTS) { const idx = vals.map((x) => L.findIndex((w) => w.toLowerCase() === x.v.toLowerCase())); if (idx.every((k) => k >= 0)) { const step = n > 1 ? idx[1] - idx[0] : 1; const cap = (w) => (vals[0].v === vals[0].v.toUpperCase() ? w.toUpperCase() : w); return (i) => cap(L[(((idx[0] + step * i) % L.length) + L.length) % L.length]); } }
      const m = vals.map((x) => /^(.*?)(\d+)(\D*)$/.exec(x.v));
      if (m.every(Boolean) && m.every((x) => x[1] === m[0][1] && x[3] === m[0][3])) { const a = +m[0][2]; const step = n > 1 ? +m[1][2] - a : 1; const pad = m[0][2].length; return (i) => `${m[0][1]}${String(a + step * i).padStart(m[0][2].startsWith('0') ? pad : 0, '0')}${m[0][3]}`; }
    }
    return null;
  }
  O.fill = (src, target) => {
    const s = sh(); if (!guard()) return; const cells = [];
    const vertical = target.c1 === src.c1 && target.c2 === src.c2;
    GS.tx('AutoFill', () => {
      const lines = vertical ? range(src.c1, src.c2) : range(src.r1, src.r2);
      for (const ln of lines) {
        const srcVals = (vertical ? range(src.r1, src.r2) : range(src.c1, src.c2)).map((i) => (vertical ? GS.getCell(s, i, ln) : GS.getCell(s, ln, i)));
        const ser = seriesFor(srcVals);
        const len = srcVals.length;
        const srcStart = vertical ? src.r1 : src.c1, srcEnd = vertical ? src.r2 : src.c2;
        const tStart = vertical ? target.r1 : target.c1, tEnd = vertical ? target.r2 : target.c2;
        for (let i = tStart; i <= tEnd; i++) {
          if (i >= srcStart && i <= srcEnd) continue;
          const off = i - srcStart; const k = ((off % len) + len) % len; const from = srcVals[k];
          const r = vertical ? i : ln, c = vertical ? ln : i;
          if (!from) { GS.setCell(s, r, c, { v: null, f: null, s: null }); cells.push({ sh: s, r, c }); continue; }
          if (from.f != null) { const fr = vertical ? srcStart + k : ln, fc = vertical ? ln : srcStart + k; GS.setCell(s, r, c, { f: GS.shiftFormula(from.f, r - fr, c - fc), v: null, s: from.s ? GS.cloneStyle(from.s) : null }); }
          else if (ser) GS.setCell(s, r, c, { v: ser(off), s: from.s ? GS.cloneStyle(from.s) : null });
          else GS.setCell(s, r, c, { v: from.v ?? null, s: from.s ? GS.cloneStyle(from.s) : null, dv: from.dv ? JSON.parse(JSON.stringify(from.dv)) : null });
          cells.push({ sh: s, r, c });
        }
      }
    });
    recalc(cells); G().render();
  };
  const range = (a, b) => { const o = []; for (let i = a; i <= b; i++) o.push(i); return o; };
  O.fillDir = (dir) => {
    const g = sel();
    if (dir === 'down') { if (g.r1 === g.r2) { if (g.r1 === 0) return; O.fill({ ...g, r1: g.r1 - 1, r2: g.r1 - 1 }, { ...g, r1: g.r1 - 1 }); } else O.fill({ ...g, r2: g.r1 }, g); }
    else if (g.c1 === g.c2) { if (g.c1 === 0) return; O.fill({ ...g, c1: g.c1 - 1, c2: g.c1 - 1 }, { ...g, c1: g.c1 - 1 }); } else O.fill({ ...g, c2: g.c1 }, g);
  };
  O.fillDownToData = () => { const s = sh(); const g = sel(); const c = g.c1 > 0 ? g.c1 - 1 : g.c2 + 1; let r = g.r2; while (!GS.isEmpty(GS.getCell(s, r + 1, c))) r++; if (r > g.r2) { O.fill(g, { ...g, r2: r }); G().select(g.r1, g.c1, r, g.c2, { noScroll: true }); } };

  // ------------------------------------------------------------------ current region / select
  O.currentRegion = (s = sh(), r = s.sel.ar, c = s.sel.ac) => {
    let g = { r1: r, c1: c, r2: r, c2: c }; let grown = true; const filled = (rr, cc) => rr >= 0 && cc >= 0 && !GS.isEmpty(GS.getCell(s, rr, cc));
    while (grown) {
      grown = false;
      for (let cc = g.c1 - 1; cc <= g.c2 + 1; cc++) { if (filled(g.r1 - 1, cc)) { g.r1--; grown = true; break; } }
      for (let cc = g.c1 - 1; cc <= g.c2 + 1; cc++) { if (filled(g.r2 + 1, cc)) { g.r2++; grown = true; break; } }
      for (let rr = g.r1 - 1; rr <= g.r2 + 1; rr++) { if (filled(rr, g.c1 - 1)) { g.c1--; grown = true; break; } }
      for (let rr = g.r1 - 1; rr <= g.r2 + 1; rr++) { if (filled(rr, g.c2 + 1)) { g.c2++; grown = true; break; } }
    }
    return g;
  };
  O.selectAll = () => { const s = sh(); const reg = O.currentRegion(); const cur = sel(); if (!GS.isEmpty(GS.getCell(s, s.sel.ar, s.sel.ac)) && !(cur.r1 === reg.r1 && cur.r2 === reg.r2 && cur.c1 === reg.c1 && cur.c2 === reg.c2) && (reg.r2 > reg.r1 || reg.c2 > reg.c1)) G().select(reg.r1, reg.c1, reg.r2, reg.c2, { ar: s.sel.ar, ac: s.sel.ac, noScroll: true }); else G().select(0, 0, GS.MAX_ROWS - 1, GS.MAX_COLS - 1, { ar: s.sel.ar, ac: s.sel.ac, noScroll: true }); };

  // ------------------------------------------------------------------ sort & filter
  const cmpVals = (a, b) => {
    const ea = a == null || a === '', eb = b == null || b === ''; if (ea || eb) return ea && eb ? 0 : ea ? 1 : -1; // blanks last
    const ta = typeof a === 'number' ? 0 : typeof a === 'string' ? 1 : typeof a === 'boolean' ? 2 : 3; const tb = typeof b === 'number' ? 0 : typeof b === 'string' ? 1 : typeof b === 'boolean' ? 2 : 3;
    if (ta !== tb) return ta - tb;
    if (ta === 1) return a.localeCompare(b, GS.locale.lang, { sensitivity: 'base', numeric: true });
    return a < b ? -1 : a > b ? 1 : 0;
  };
  O.detectHeader = (s, g) => { if (g.r2 <= g.r1) return false; let txt = 0, numBelow = 0; for (let c = g.c1; c <= g.c2; c++) { const v = GS.getCell(s, g.r1, c)?.v; if (typeof v === 'string') txt++; const b = GS.getCell(s, g.r1 + 1, c)?.v; if (typeof b !== 'string' && b != null) numBelow++; } const hdrBold = GS.getCell(s, g.r1, g.c1)?.s?.font?.bold && !GS.getCell(s, g.r1 + 1, g.c1)?.s?.font?.bold; return hdrBold || (txt === g.c2 - g.c1 + 1 && numBelow > 0); };
  O.sortRange = (g, keys, header) => {
    const s = sh(); if (!guard()) return;
    const start = header ? g.r1 + 1 : g.r1; if (start >= g.r2 + (header ? 1 : 0) && start > g.r2) return;
    const rows = []; for (let r = start; r <= g.r2; r++) { const row = []; for (let c = g.c1; c <= g.c2; c++) row.push(GS.getCell(s, r, c) || null); rows.push({ r, row }); }
    rows.sort((A, B) => { for (const k of keys) { const i = k.c - g.c1; const d = cmpVals(A.row[i]?.v, B.row[i]?.v); if (d) return k.desc ? -d : d; } return A.r - B.r; });
    const cells = [];
    GS.tx('Sort', () => rows.forEach((it, i) => { const r = start + i; it.row.forEach((cell, j) => { const c = g.c1 + j; const nc = cell ? { ...cell } : null; if (nc?.f != null) nc.f = GS.shiftFormula(nc.f, r - it.r, 0); GS.setCell(s, r, c, nc ? { v: nc.v ?? null, f: nc.f ?? null, s: nc.s ?? null, note: nc.note ?? null, link: nc.link ?? null, dv: nc.dv ?? null } : { v: null, f: null, s: null, note: null, link: null, dv: null }); cells.push({ sh: s, r, c }); }); }));
    recalc(cells); GS.calc.recalcSheet(s); G().render();
  };
  O.quickSort = (desc) => {
    const s = sh(); let g = sel(); const single = g.r1 === g.r2 && g.c1 === g.c2;
    if (single || isFullCols(g)) g = s.filter ? { r1: s.filter.r1, c1: s.filter.c1, r2: s.filter.r2, c2: s.filter.c2 } : O.currentRegion();
    const header = s.filter ? true : O.detectHeader(s, g);
    O.sortRange(g, [{ c: s.sel.ac, desc }], header);
  };
  O.toggleFilter = () => {
    const s = sh();
    if (s.filter) { GS.tx('Filter', () => GS.structural(s, () => { s.filter.hiddenRows?.forEach((r) => s.rows.hide(r, false)); s.filter = null; }, { t: 'filter' })); G().render(); return; }
    let g = sel(); if (g.r1 === g.r2 && g.c1 === g.c2) g = O.currentRegion();
    if (g.r2 === g.r1 && GS.isEmpty(GS.getCell(s, g.r1, g.c1))) { GS.toast('Select a cell in a range with data first.'); return; }
    GS.tx('Filter', () => GS.structural(s, () => { s.filter = { r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2, crit: {}, hiddenRows: [] }; }, { t: 'filter' }));
    G().render();
  };
  O.applyFilter = () => {
    const s = sh(); const f = s.filter; if (!f) return;
    const u = GS.used(s); f.r2 = Math.max(f.r2, Math.min(u.r2, f.r2 + 1000));
    GS.tx('Filter', () => GS.structural(s, () => {
      (f.hiddenRows || []).forEach((r) => s.rows.hide(r, false)); f.hiddenRows = [];
      for (let r = f.r1 + 1; r <= f.r2; r++) {
        for (const [cS, crit] of Object.entries(f.crit || {})) {
          const c = +cS; const cell = GS.getCell(s, r, c); const text = GS.formatValue(cell?.v, cell?.s?.numFmt);
          let ok = true;
          if (crit.values) ok = crit.values.includes(text);
          if (ok && crit.cond) { const v = cell?.v; const a = crit.cond.value; ok = { contains: String(text).toLowerCase().includes(String(a).toLowerCase()), gt: v > +a, lt: v < +a, eq: String(text).toLowerCase() === String(a).toLowerCase(), top: true }[crit.cond.op] ?? true; }
          if (!ok) { s.rows.hide(r, true); f.hiddenRows.push(r); break; }
        }
      }
    }, { t: 'filter' }));
    G().render(); GS.onSelection?.();
  };
  O.filterMenu = (c, pt) => {
    const s = sh(); const f = s.filter; if (!f) return;
    const vals = new Map(); for (let r = f.r1 + 1; r <= f.r2; r++) { const cell = GS.getCell(s, r, c); const t = GS.formatValue(cell?.v, cell?.s?.numFmt); vals.set(t, (vals.get(t) || 0) + 1); }
    const list = [...vals.keys()].sort((a, b) => (a === '' ? 1 : b === '' ? -1 : a.localeCompare(b, undefined, { numeric: true })));
    const cur = f.crit?.[c]?.values; const { esc, ic } = GS;
    const p = GS.popup(GS.at(pt.x, pt.y), `<div class="flt"><div class="mi" data-x="az">${ic('arrow_upward')}<span class="ml">Sort A to Z</span></div><div class="mi" data-x="za">${ic('arrow_downward')}<span class="ml">Sort Z to A</span></div><div class="msep"></div><div class="mi ${f.crit?.[c] ? '' : 'dis'}" data-x="clear">${ic('filter_alt_off')}<span class="ml">Clear Filter From "${esc(GS.formatValue(GS.getCell(s, f.r1, c)?.v) || GS.colName(c))}"</span></div><div class="msep"></div><div class="flt-search">${ic('search')}<input placeholder="Search"></div><div class="flt-list"><label class="chk"><input type="checkbox" data-all checked> (Select All)</label>${list.map((v, i) => `<label class="chk"><input type="checkbox" data-i="${i}" ${!cur || cur.includes(v) ? 'checked' : ''}> ${v === '' ? '(Blanks)' : esc(v)}</label>`).join('')}</div><div class="mf"><button class="btn primary" data-x="ok">OK</button><button class="btn" data-x="cancel">Cancel</button></div></div>`);
    const boxes = [...p.querySelectorAll('input[data-i]')]; const all = p.querySelector('input[data-all]'); all.checked = boxes.every((b) => b.checked);
    all.onchange = () => boxes.forEach((b) => { if (b.closest('label').style.display !== 'none') b.checked = all.checked; });
    p.querySelector('.flt-search input').oninput = (e) => { const q = e.target.value.toLowerCase(); boxes.forEach((b) => { b.closest('label').style.display = list[+b.dataset.i].toLowerCase().includes(q) ? '' : 'none'; }); };
    p.querySelector('[data-x=az]').onclick = () => { GS.closePopups(); G().select(f.r1 + 1, c, f.r1 + 1, c, { noScroll: true }); O.sortRange(f, [{ c }], true); };
    p.querySelector('[data-x=za]').onclick = () => { GS.closePopups(); O.sortRange(f, [{ c, desc: true }], true); };
    p.querySelector('[data-x=clear]').onclick = () => { GS.closePopups(); delete f.crit[c]; O.applyFilter(); };
    p.querySelector('[data-x=ok]').onclick = () => { GS.closePopups(); const chosen = boxes.filter((b) => b.checked && b.closest('label').style.display !== 'none').map((b) => list[+b.dataset.i]); if (chosen.length === list.length) delete f.crit[c]; else f.crit[c] = { values: chosen }; O.applyFilter(); };
    p.querySelector('[data-x=cancel]').onclick = () => GS.closePopups();
  };
  O.removeDuplicates = async () => {
    const s = sh(); let g = sel(); if (g.r1 === g.r2 && g.c1 === g.c2) g = O.currentRegion();
    const header = O.detectHeader(s, g);
    const cols = range(g.c1, g.c2);
    const res = await GS.dialog('Remove Duplicates', `<p>To delete duplicate values, select one or more columns that contain duplicates.</p><label class="chk"><input type="checkbox" id="rdH" ${header ? 'checked' : ''}> My data has headers</label><div class="cs-list">${cols.map((c) => `<label class="chk"><input type="checkbox" data-c="${c}" checked> ${GS.esc(header ? GS.formatValue(GS.getCell(s, g.r1, c)?.v) || `Column ${GS.colName(c)}` : `Column ${GS.colName(c)}`)}</label>`).join('')}</div>`, [{ label: 'OK', primary: true, run: (sc) => ({ header: sc.querySelector('#rdH').checked, cols: [...sc.querySelectorAll('[data-c]:checked')].map((b) => +b.dataset.c) }) }, { label: 'Cancel', value: null }]);
    if (!res || !res.cols.length) return;
    const start = res.header ? g.r1 + 1 : g.r1; const seen = new Set(); const keep = [];
    for (let r = start; r <= g.r2; r++) { const k = res.cols.map((c) => String(GS.getCell(s, r, c)?.v ?? '').toLowerCase()).join('\u0001'); if (seen.has(k)) continue; seen.add(k); keep.push(r); }
    const removed = g.r2 - start + 1 - keep.length; const cells = [];
    GS.tx('Remove Duplicates', () => { const rows = keep.map((r) => range(g.c1, g.c2).map((c) => GS.getCell(s, r, c) || null)); for (let i = 0; i <= g.r2 - start; i++) { const r = start + i; range(g.c1, g.c2).forEach((c, j) => { const cell = rows[i]?.[j]; GS.setCell(s, r, c, cell ? { v: cell.v ?? null, f: cell.f ?? null, s: cell.s ?? null } : { v: null, f: null, s: null }); cells.push({ sh: s, r, c }); }); } });
    recalc(cells); G().render();
    GS.dialog('geeSheets', `<p>${removed} duplicate value${removed === 1 ? '' : 's'} found and removed; ${keep.length} unique value${keep.length === 1 ? '' : 's'} remain.</p>`);
  };
  O.textToColumns = async () => {
    const s = sh(); const g = sel();
    const delim = await GS.dialog('Convert Text to Columns', `<p>Split the selected cells into columns using:</p>${[['\t', 'Tab'], [';', 'Semicolon'], [',', 'Comma', true], [' ', 'Space'], ['|', 'Other: |']].map(([d, l, on]) => `<label class="rad"><input type="radio" name="tc" value="${GS.esc(d)}" ${on ? 'checked' : ''}> ${l}</label>`).join('')}`, [{ label: 'Finish', primary: true, run: (sc) => sc.querySelector('input[name=tc]:checked').value }, { label: 'Cancel', value: null }], { width: 340 });
    if (delim == null) return; const cells = [];
    GS.tx('Text to Columns', () => { for (let r = g.r1; r <= clampUsed(s, g).r2; r++) { const cell = GS.getCell(s, r, g.c1); if (!cell || typeof cell.v !== 'string') continue; cell.v.split(delim).forEach((part, j) => { const inp = GS.parseInput(part.trim()); GS.setCell(s, r, g.c1 + j, { v: inp.v }); cells.push({ sh: s, r, c: g.c1 + j }); }); } });
    recalc(cells); G().render();
  };

  // ------------------------------------------------------------------ clipboard
  const tsvEscape = (t) => (/[\t\n"]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t);
  function copyPayload(s, g) {
    const rows = []; const html = []; const cells = [];
    for (let r = g.r1; r <= g.r2; r++) {
      if (s.rows.size(r) === 0 && s.filter) continue;
      const row = []; const hrow = []; const crow = [];
      for (let c = g.c1; c <= g.c2; c++) {
        const cell = GS.getCell(s, r, c); const t = GS.formatValue(cell?.v, cell?.s?.numFmt); row.push(tsvEscape(t)); crow.push(cell ? JSON.parse(JSON.stringify(cell)) : null);
        const st = cell?.s || {}; const css = [st.font?.bold && 'font-weight:bold', st.font?.italic && 'font-style:italic', st.font?.color && `color:${st.font.color}`, st.fill && `background:${st.fill}`, st.font?.size && `font-size:${st.font.size}pt`, st.align?.h && `text-align:${st.align.h}`].filter(Boolean).join(';');
        hrow.push(`<td${css ? ` style="${css}"` : ''}>${GS.esc(t)}</td>`);
      }
      rows.push(row.join('\t')); html.push(`<tr>${hrow.join('')}</tr>`); cells.push(crow);
    }
    return { text: rows.join('\r\n'), html: `<table>${html.join('')}</table>`, cells };
  }
  O.copy = (cut, e) => {
    const s = sh(); const g = ranges().length > 1 ? sel() : sel(); const gg = clampUsed(s, g);
    const p = copyPayload(s, gg);
    GS.clip = { sid: s.id, g: gg, cells: p.cells, text: p.text, cut };
    G().clipSrc = { sid: s.id, g: gg };
    if (e?.clipboardData) { e.clipboardData.setData('text/plain', p.text); e.clipboardData.setData('text/html', p.html); e.preventDefault(); }
    else navigator.clipboard?.writeText(p.text).catch(() => {});
    G().render();
  };
  function parseTSV(text) {
    const rows = []; let row = []; let cur = ''; let q = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) { if (ch === '"' && text[i + 1] === '"') { cur += '"'; i++; } else if (ch === '"') q = false; else cur += ch; continue; }
      if (ch === '"' && cur === '') q = true; else if (ch === '\t') { row.push(cur); cur = ''; } else if (ch === '\n' || ch === '\r') { if (ch === '\r' && text[i + 1] === '\n') i++; row.push(cur); rows.push(row); row = []; cur = ''; } else cur += ch;
    }
    if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
    return rows;
  }
  O.parseTSV = parseTSV;
  function parseHtmlTable(html) {
    const doc = new DOMParser().parseFromString(html, 'text/html'); const tbl = doc.querySelector('table'); if (!tbl) return null;
    const out = []; const spans = {};
    tbl.querySelectorAll('tr').forEach((tr, ri) => {
      const row = []; let ci = 0;
      const skip = () => { while (spans[`${ri}:${ci}`]) { row[ci] = null; ci++; } };
      tr.querySelectorAll('td,th').forEach((td) => {
        skip();
        const st = td.getAttribute('style') || ''; const css = td.style; const s = {};
        if (/bold|[6-9]00/.test(css.fontWeight) || td.tagName === 'TH' || td.querySelector('b,strong')) s.font = { ...(s.font || {}), bold: true };
        if (css.fontStyle === 'italic' || td.querySelector('i,em')) s.font = { ...(s.font || {}), italic: true };
        if (css.color) s.font = { ...(s.font || {}), color: toHex(css.color) };
        if (css.backgroundColor) s.fill = toHex(css.backgroundColor);
        if (css.textAlign) s.align = { h: css.textAlign };
        void st;
        const text = td.innerText ?? td.textContent;
        row[ci] = { text: text.replace(/\u00a0/g, ' '), s: Object.keys(s).length ? s : null };
        const cs = +td.getAttribute('colspan') || 1, rs = +td.getAttribute('rowspan') || 1;
        for (let a = 0; a < rs; a++) for (let b = 0; b < cs; b++) if (a || b) spans[`${ri + a}:${ci + b}`] = true;
        ci += cs;
      });
      skip(); out.push(row);
    });
    return out;
  }
  const toHex = (c) => { const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(c); return m ? `#${[m[1], m[2], m[3]].map((x) => (+x).toString(16).padStart(2, '0')).join('')}` : c; };
  O.paste = (e, mode = 'all') => {
    const s = sh(); if (!guard()) return; const g = sel(); const at = { r: g.r1, c: g.c1 };
    const text = e?.clipboardData?.getData('text/plain'); const html = e?.clipboardData?.getData('text/html');
    const clip = GS.clip;
    const internal = clip && (text == null || text.replace(/\r/g, '') === clip.text.replace(/\r/g, ''));
    const cells = [];
    if (internal) {
      const src = clip.cells; const h = src.length, w = src[0]?.length || 0;
      const reps = { r: Math.max(1, Math.floor((g.r2 - g.r1 + 1) / h)) || 1, c: Math.max(1, Math.floor((g.c2 - g.c1 + 1) / w)) || 1 };
      const tile = (g.r2 - g.r1 + 1) % h === 0 && (g.c2 - g.c1 + 1) % w === 0 ? reps : { r: 1, c: 1 };
      const srcSheet = GS.wb.sheets.find((x) => x.id === clip.sid);
      GS.tx(clip.cut ? 'Cut' : 'Paste', () => {
        if (clip.cut && srcSheet) for (let r = clip.g.r1; r <= clip.g.r2; r++) for (let c = clip.g.c1; c <= clip.g.c2; c++) { GS.setCell(srcSheet, r, c, { v: null, f: null, s: null, note: null, link: null, dv: null }); cells.push({ sh: srcSheet, r, c }); }
        for (let tr = 0; tr < tile.r; tr++) for (let tc = 0; tc < tile.c; tc++) for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) {
          const cell = src[i][j]; const r = at.r + tr * h + (mode === 'transpose' ? j : i), c = at.c + tc * w + (mode === 'transpose' ? i : j);
          const dr = r - (clip.g.r1 + i), dc = c - (clip.g.c1 + j);
          const patch = {};
          if (mode === 'all' || mode === 'transpose' || mode === 'values' || mode === 'formulas' || mode === 'noBorders') { if (cell?.f != null && mode !== 'values') { patch.f = clip.cut ? cell.f : GS.shiftFormula(cell.f, dr, dc); patch.v = null; } else { patch.v = cell?.v ?? null; patch.f = null; } }
          if (mode === 'all' || mode === 'transpose' || mode === 'formats' || mode === 'noBorders') { patch.s = cell?.s ? GS.cloneStyle(cell.s) : null; if (mode === 'noBorders' && patch.s) { delete patch.s.border; } }
          if (mode === 'all' || mode === 'transpose') { patch.note = cell?.note ?? null; patch.link = cell?.link ?? null; patch.dv = cell?.dv ?? null; }
          GS.setCell(s, r, c, patch); cells.push({ sh: s, r, c });
        }
      });
      if (clip.cut) { GS.clip = null; G().clipSrc = null; }
      const rows = (mode === 'transpose' ? w : h) * tile.r, cols = (mode === 'transpose' ? h : w) * tile.c;
      G().select(at.r, at.c, at.r + rows - 1, at.c + cols - 1, { noScroll: true });
    } else {
      const table = html && /<table/i.test(html) ? parseHtmlTable(html) : null;
      const rows = table || parseTSV(String(text || '').replace(/\r?\n$/, '')).map((r) => r.map((t) => ({ text: t, s: null })));
      if (!rows.length) return;
      GS.tx('Paste', () => rows.forEach((row, i) => row.forEach((cell, j) => {
        if (!cell) return; const r = at.r + i, c = at.c + j;
        const t = cell.text; const patch = {};
        if (mode !== 'formats') { if (t.startsWith('=') && t.length > 1) { patch.f = t.slice(1); patch.v = null; } else { const inp = GS.parseInput(t.trim() === t ? t : t.trim()); patch.v = inp.v; patch.f = null; if (inp.fmt) patch.s = { numFmt: inp.fmt }; } }
        if (cell.s && mode !== 'values') patch.s = GS.mergeStyle(patch.s, cell.s);
        GS.setCell(s, r, c, patch); cells.push({ sh: s, r, c });
      })));
      const maxW = Math.max(...rows.map((r) => r.length));
      G().select(at.r, at.c, at.r + rows.length - 1, at.c + maxW - 1, { noScroll: true });
    }
    recalc(cells); G().render();
  };
  O.pasteSpecial = async (mode) => {
    if (!GS.clip) { GS.toast('Copy some cells in geeSheets first.'); return; }
    if (!mode) mode = await GS.dialog('Paste Special', [['all', 'All'], ['formulas', 'Formulas'], ['values', 'Values'], ['formats', 'Formats'], ['noBorders', 'All except borders'], ['transpose', 'Transpose']].map(([v, l], i) => `<label class="rad"><input type="radio" name="ps" value="${v}" ${i === 0 ? 'checked' : ''}> ${l}</label>`).join(''), [{ label: 'OK', primary: true, run: (sc) => sc.querySelector('input[name=ps]:checked').value }, { label: 'Cancel', value: null }], { width: 300 });
    if (mode) O.paste(null, mode);
  };

  // ------------------------------------------------------------------ misc commands
  O.autoSum = (fn = 'SUM') => {
    const s = sh(); const g = sel();
    if (g.r1 === g.r2 && g.c1 === g.c2) {
      const r = g.r1, c = g.c1; let r0 = r - 1; while (r0 >= 0 && typeof GS.getCell(s, r0, c)?.v === 'number') r0--;
      let range = null;
      if (r0 < r - 1) range = `${GS.addr(r0 + 1, c)}:${GS.addr(r - 1, c)}`;
      else { let c0 = c - 1; while (c0 >= 0 && typeof GS.getCell(s, r, c0)?.v === 'number') c0--; if (c0 < c - 1) range = `${GS.addr(r, c0 + 1)}:${GS.addr(r, c - 1)}`; }
      G().startEdit(`=${fn}(${range || ''})`); return;
    }
    // multi-cell: put totals below each column
    const cells = []; const below = g.r2 + 1;
    GS.tx('AutoSum', () => { for (let c = g.c1; c <= g.c2; c++) { GS.setCell(s, below, c, { f: `${fn}(${GS.addr(g.r1, c)}:${GS.addr(g.r2, c)})`, v: null }); cells.push({ sh: s, r: below, c }); } });
    recalc(cells); G().render();
  };
  O.insertNow = (kind) => { const s = sh(); const now = new Date(); const serial = (Date.UTC(now.getFullYear(), now.getMonth(), now.getDate(), now.getHours(), now.getMinutes(), now.getSeconds()) - Date.UTC(1899, 11, 30)) / 86400000; const v = kind === 'time' ? serial % 1 : Math.floor(serial); const r = s.sel.ar, c = s.sel.ac; GS.tx('Insert Date', () => GS.setCell(s, r, c, { v, s: GS.mergeStyle(GS.getCell(s, r, c)?.s, { numFmt: kind === 'time' ? 'h:mm' : GS.locale.dateFmt }) })); recalc([{ sh: s, r, c }]); G().render(); };
  O.toggleFormulas = () => { GS.calc.showFormulas = !GS.calc.showFormulas; GS.ribbon?.update(); G().render(); };
  O.setZoom = (pct) => { const s = sh(); const v = Math.max(10, Math.min(400, Math.round(pct))); const cx = G().scroller().scrollLeft / G().zoom(), cy = G().scroller().scrollTop / G().zoom(); s.zoom = v; G().renderNow(); G().scroller().scrollLeft = cx * v / 100; G().scroller().scrollTop = cy * v / 100; G().render(); GS.updateStatus?.(); };
  O.freeze = (kind) => {
    const s = sh(); const sc = s.scroll || { x: 0, y: 0 };
    GS.tx('Freeze Panes', () => GS.structural(s, () => {
      if (kind === 'unfreeze' || (kind === 'panes' && (s.frozen.rows || s.frozen.cols))) s.frozen = { rows: 0, cols: 0 };
      else if (kind === 'row') s.frozen = { rows: s.rows.indexAt(sc.y) + 1, cols: 0 };
      else if (kind === 'col') s.frozen = { rows: 0, cols: s.cols.indexAt(sc.x) + 1 };
      else s.frozen = { rows: s.sel.ar, cols: s.sel.ac };
    }, { t: 'frozen' }), { force: true });
    G().scroller().scrollTop = 0; G().scroller().scrollLeft = 0; G().render(); GS.ribbon?.update();
  };
  O.openLink = (url) => {
    if (/^#/.test(url) || /^'?[^!]+'?!/.test(url)) { const m = /^#?(?:'?(.+?)'?!)?(.+)$/.exec(url); const tgt = m[1] ? GS.sheetByName(m[1]) : sh(); if (tgt) { O.switchSheet(GS.wb.sheets.indexOf(tgt)); const g = GS.parseRange(m[2]); if (g) G().select(g.r1, g.c1, g.r2, g.c2); } return; }
    if (/^https?:|^mailto:/i.test(url)) window.host?.openExternal(url);
  };
  O.cycleAbsolute = (ed) => { // F4: A1 -> $A$1 -> A$1 -> $A1 -> A1
    const v = ed.value; const pos = ed.selectionStart; const re = /\$?[A-Za-z]{1,3}\$?\d+/g; let m;
    while ((m = re.exec(v))) { if (pos >= m.index && pos <= m.index + m[0].length) { const ref = m[0]; const p = /(\$?)([A-Za-z]+)(\$?)(\d+)/.exec(ref); const st = (p[1] ? 1 : 0) * 2 + (p[3] ? 1 : 0); const next = { 0: '$$', 3: '_$', 1: '$_', 2: '__' }[st]; const nr = `${next[0] === '$' ? '$' : ''}${p[2]}${next[1] === '$' ? '$' : ''}${p[4]}`; ed.value = v.slice(0, m.index) + nr + v.slice(m.index + ref.length); const np = m.index + nr.length; ed.setSelectionRange(np, np); GS.onEditChange?.(ed.value); return; } }
  };

  // ------------------------------------------------------------------ sheets
  O.switchSheet = (i) => {
    if (i < 0 || i >= GS.wb.sheets.length) return;
    if (GS.grid.editing && !GS.grid.isFormulaEditing()) G().commit();
    if (GS.wb.sheets[i].hidden) return;
    GS.wb.active = i; G().extra = []; G().syncScroll(); G().renderNow(); GS.renderTabs?.(); GS.onSelection?.(); GS.objects?.render();
  };
  const uniqueName = (base) => { let n = 1; let name = base; while (GS.sheetByName(name)) name = `${base.replace(/\s*\(\d+\)$/, '')} (${++n})`; return name; };
  O.addSheet = (name) => {
    let i = 1; while (GS.sheetByName(`Sheet${i}`)) i++;
    const s = GS.newSheet(name || `Sheet${i}`);
    GS.tx('Insert Sheet', () => GS.wbOp(() => { GS.wb.sheets.splice(GS.wb.active + 1, 0, s); GS.wb.active += 1; }, { t: 'addSheet', sh: s }), { force: !GS.readOnly });
    O.switchSheet(GS.wb.active);
  };
  O.deleteSheet = async (i = GS.wb.active) => {
    if (GS.wb.sheets.filter((x) => !x.hidden).length <= 1) { GS.toast('A workbook must contain at least one visible worksheet.'); return; }
    const s = GS.wb.sheets[i]; const hasData = s.cells.size > 0;
    if (hasData && !(await GS.confirm('Delete', `The sheet "${s.name}" might contain data. Do you want to delete it? (You can undo this with Ctrl+Z.)`, 'Delete'))) return;
    GS.tx('Delete Sheet', () => GS.wbOp(() => { GS.wb.sheets.splice(i, 1); GS.wb.active = Math.min(GS.wb.active, GS.wb.sheets.length - 1); }, { t: 'deleteSheet', sh: s }));
    GS.calc.rebuild({ keepRemote: true }); O.switchSheet(GS.wb.active);
  };
  O.renameSheet = async (i = GS.wb.active, name) => {
    const s = GS.wb.sheets[i];
    if (name == null) name = await GS.prompt('Rename Sheet', 'Sheet name:', s.name);
    if (!name || name === s.name) return;
    name = name.replace(/[\\/?*[\]:]/g, '').slice(0, 31).trim(); if (!name) return;
    if (GS.sheetByName(name) && GS.sheetByName(name) !== s) { GS.toast('That name is already taken. Try a different one.'); return; }
    const old = s.name;
    GS.tx('Rename Sheet', () => {
      GS.structural(s, () => { s.name = name; }, { t: 'renameSheet', name });
      // update references to the old name
      const re = new RegExp(`(^|[^\\w'])(?:'${old.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/'/g, "''")}'|${/^[A-Za-z_][\w.]*$/.test(old) ? old.replace(/[.]/g, '\\.') : '\\u0000'})!`, 'g');
      for (const x of GS.wb.sheets) for (const [, cell] of x.cells) if (cell.f != null && re.test(cell.f)) { re.lastIndex = 0; GS.structural(x, () => { for (const [, c2] of x.cells) if (c2.f != null) c2.f = c2.f.replace(re, (m, pre) => `${pre}${GS.quoteSheet(name)}!`); }); break; }
    });
    GS.calc.rebuild({ keepRemote: true }); GS.renderTabs?.(); GS.updateTitle?.();
  };
  O.duplicateSheet = (i = GS.wb.active) => {
    const src = GS.wb.sheets[i]; const s = GS.newSheet(uniqueName(`${src.name} (2)`)); GS.restoreSheet(s, GS.snapshotSheet(src)); s.name = uniqueName(`${src.name} (2)`); s.gid = null;
    GS.tx('Move or Copy', () => GS.wbOp(() => { GS.wb.sheets.splice(i + 1, 0, s); GS.wb.active = i + 1; }, { t: 'addSheet', sh: s, copyOf: src }));
    GS.calc.rebuild({ keepRemote: true }); O.switchSheet(i + 1);
  };
  O.moveSheet = (from, to) => { if (from === to) return; GS.tx('Move Sheet', () => GS.wbOp(() => { const [s] = GS.wb.sheets.splice(from, 1); GS.wb.sheets.splice(to, 0, s); GS.wb.active = to; }, { t: 'moveSheet', from, to })); GS.renderTabs?.(); };
  O.tabColor = (i, color) => { const s = GS.wb.sheets[i]; GS.tx('Tab Color', () => GS.structural(s, () => { s.tabColor = color; }, { t: 'tabColor' })); GS.renderTabs?.(); };
  O.hideSheet = (i, on) => { if (on && GS.wb.sheets.filter((x) => !x.hidden).length <= 1) { GS.toast('A workbook must contain at least one visible worksheet.'); return; } const s = GS.wb.sheets[i]; GS.tx(on ? 'Hide Sheet' : 'Unhide Sheet', () => GS.structural(s, () => { s.hidden = on; }, { t: 'hideSheet', on })); if (on && GS.wb.active === i) O.switchSheet(GS.wb.sheets.findIndex((x) => !x.hidden)); GS.renderTabs?.(); };
  O.protectSheet = () => { const s = sh(); GS.tx(s.protected ? 'Unprotect Sheet' : 'Protect Sheet', () => GS.structural(s, () => { s.protected = !s.protected; }, { t: 'protect' }), { force: true }); GS.toast(s.protected ? 'Sheet protected. Cells can be selected but not changed.' : 'Sheet unprotected.'); GS.ribbon?.update(); };

  // ------------------------------------------------------------------ context menu
  O.contextMenu = (e) => {
    const s = sh(); const g = sel(); const at = GS.at(e.clientX, e.clientY);
    const cell = GS.getCell(s, s.sel.ar, s.sel.ac);
    const pasteSub = [{ label: 'Paste', icon: 'content_paste', run: () => document.execCommand('paste') || O.paste(null) }, { label: 'Values', icon: 'looks_one', run: () => O.pasteSpecial('values') }, { label: 'Formulas', icon: 'functions', run: () => O.pasteSpecial('formulas') }, { label: 'Formatting', icon: 'format_paint', run: () => O.pasteSpecial('formats') }, { label: 'Transpose', icon: 'swap_horiz', run: () => O.pasteSpecial('transpose') }, '-', { label: 'Paste Special...', run: () => O.pasteSpecial() }];
    const common = [{ label: 'Cut', icon: 'content_cut', kbd: 'Ctrl+X', run: () => O.copy(true) }, { label: 'Copy', icon: 'content_copy', kbd: 'Ctrl+C', run: () => O.copy(false) }, { label: 'Paste Options', icon: 'content_paste', sub: pasteSub }, '-'];
    if (isFullCols(g)) return GS.menu(at, [...common, { label: 'Insert', run: () => O.insert('cols') }, { label: 'Delete', run: () => O.remove('cols') }, { label: 'Clear Contents', run: () => O.clear('contents') }, '-', { label: 'Format Cells...', icon: 'format_shapes', run: () => GS.dialogs.formatCells() }, { label: 'Column Width...', run: () => O.sizeDialog('c') }, { label: 'Hide', run: () => O.hide('c', true) }, { label: 'Unhide', run: () => O.hide('c', false) }]);
    if (isFullRows(g)) return GS.menu(at, [...common, { label: 'Insert', run: () => O.insert('rows') }, { label: 'Delete', run: () => O.remove('rows') }, { label: 'Clear Contents', run: () => O.clear('contents') }, '-', { label: 'Format Cells...', icon: 'format_shapes', run: () => GS.dialogs.formatCells() }, { label: 'Row Height...', run: () => O.sizeDialog('r') }, { label: 'Hide', run: () => O.hide('r', true) }, { label: 'Unhide', run: () => O.hide('r', false) }]);
    GS.menu(at, [...common,
      { label: 'Smart Lookup', icon: 'travel_explore', run: () => { const t = GS.formatValue(cell?.v); if (t) window.host?.openExternal(`https://www.bing.com/search?q=${encodeURIComponent(t)}`); } }, '-',
      { label: 'Insert...', run: () => O.insertCellsDialog() }, { label: 'Delete...', run: () => O.deleteCellsDialog() }, { label: 'Clear Contents', run: () => O.clear('contents') }, '-',
      { label: 'Filter', icon: 'filter_alt', sub: [{ label: s.filter ? 'Remove Filter' : 'Filter', run: O.toggleFilter }, { label: 'Filter by Selected Cell\'s Value', run: () => { if (!s.filter) O.toggleFilter(); const f = sh().filter; if (f) { f.crit[s.sel.ac] = { values: [GS.formatValue(cell?.v, cell?.s?.numFmt)] }; O.applyFilter(); } } }, { label: 'Reapply', run: O.applyFilter }] },
      { label: 'Sort', icon: 'sort', sub: [{ label: 'Sort A to Z', icon: 'arrow_upward', run: () => O.quickSort(false) }, { label: 'Sort Z to A', icon: 'arrow_downward', run: () => O.quickSort(true) }, { label: 'Custom Sort...', run: () => GS.dialogs.sort() }] }, '-',
      { label: cell?.note ? 'Edit Note' : 'New Note', icon: 'sticky_note_2', run: () => GS.dialogs.note() }, ...(cell?.note ? [{ label: 'Delete Note', run: () => O.clear('notes') }] : []),
      { label: 'Format Cells...', icon: 'format_shapes', kbd: 'Ctrl+1', run: () => GS.dialogs.formatCells() },
      { label: 'Pick From Drop-down List...', run: () => GS.dialogs.pickFromList() },
      { label: 'Define Name...', run: () => GS.dialogs.defineName() },
      { label: cell?.link ? 'Edit Link' : 'Link', icon: 'link', kbd: 'Ctrl+K', run: () => GS.dialogs.link() }, ...(cell?.link ? [{ label: 'Open Link', icon: 'open_in_new', run: () => O.openLink(cell.link) }, { label: 'Remove Link', run: () => O.clear('links') }] : []),
    ]);
  };
})(window.GS);
