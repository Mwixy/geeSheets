'use strict';
/* geeSheets — canvas grid: rendering, selection, editing, mouse & keyboard */
(function (GS) {
  const { $ } = GS;
  const G = GS.grid = { extra: [], editing: null, clipSrc: null };
  let wrap, scroller, spacer, canvas, ctx, editor, dpr = 1;
  let extentR = 1000, extentC = 60;
  const HDR_H = 22;
  const GREEN = '#107c41';
  const CHIP_COLORS = ['#ffe0b2:#e65100', '#e1bee7:#6a1b9a', '#bbdefb:#0d47a1', '#c8e6c9:#1b5e20', '#ffcdd2:#b71c1c', '#fff9c4:#827717', '#b2ebf2:#006064', '#d7ccc8:#3e2723', '#f8bbd0:#880e4f', '#dcedc8:#33691e', '#cfd8dc:#263238', '#ffe082:#ff6f00'];

  const sh = () => GS.sheet();
  const z = () => (sh().zoom || 100) / 100;
  G.zoom = z;
  const hdrW = () => (sh().headings ? Math.round(Math.max(34, 9 + 7.5 * String(Math.min(GS.MAX_ROWS, Math.ceil(extentR))).length) * z()) : 0);
  const hdrH = () => (sh().headings ? Math.round(HDR_H * z()) : 0);
  const frozenPx = () => ({ x: sh().cols.pos(sh().frozen.cols), y: sh().rows.pos(sh().frozen.rows) });

  // ------------------------------------------------------------------ geometry (wrap-relative, CSS px)
  const scrollXY = () => ({ x: scroller.scrollLeft / z(), y: scroller.scrollTop / z() });
  G.colX = (c) => { const s = sh(); const fz = frozenPx(); const p = s.cols.pos(c); return hdrW() + (c < s.frozen.cols ? p : p - scrollXY().x) * z(); };
  G.rowY = (r) => { const s = sh(); const p = s.rows.pos(r); return hdrH() + (r < s.frozen.rows ? p : p - scrollXY().y) * z(); };
  G.cellRect = (r, c) => {
    const s = sh(); const m = GS.mergeAt(s, r, c);
    if (m) { const x = G.colX(m.c1), y = G.rowY(m.r1); return { x, y, w: G.colX(m.c2) + s.cols.size(m.c2) * z() - x, h: G.rowY(m.r2) + s.rows.size(m.r2) * z() - y }; }
    return { x: G.colX(c), y: G.rowY(r), w: s.cols.size(c) * z(), h: s.rows.size(r) * z() };
  };
  function colAt(x) { const s = sh(); const fz = frozenPx(); const sx = (x - hdrW()) / z(); if (sx < fz.x) return s.cols.indexAt(Math.max(0, sx)); return s.cols.indexAt(sx + scrollXY().x); }
  function rowAt(y) { const s = sh(); const fz = frozenPx(); const sy = (y - hdrH()) / z(); if (sy < fz.y) return s.rows.indexAt(Math.max(0, sy)); return s.rows.indexAt(sy + scrollXY().y); }
  function hit(x, y) {
    const hw = hdrW(), hh = hdrH();
    if (x < hw && y < hh) return { area: 'corner' };
    if (y < hh) { const c = colAt(x); const right = G.colX(c) + sh().cols.size(c) * z(); const left = G.colX(c); return { area: 'colhdr', c, edge: Math.abs(x - right) <= 4 ? c : Math.abs(x - left) <= 3 && c > 0 ? prevVisible(sh().cols, c) : null }; }
    if (x < hw) { const r = rowAt(y); const bottom = G.rowY(r) + sh().rows.size(r) * z(); const top = G.rowY(r); return { area: 'rowhdr', r, edge: Math.abs(y - bottom) <= 3 ? r : Math.abs(y - top) <= 2 && r > 0 ? prevVisible(sh().rows, r) : null }; }
    return { area: 'cell', r: rowAt(y), c: colAt(x) };
  }
  const prevVisible = (axis, i) => { let j = i - 1; while (j > 0 && axis.size(j) === 0) j--; return j; };

  // ------------------------------------------------------------------ text measurement
  const mcache = new Map();
  const measure = (font, text) => { const k = font + '\u0001' + text; let w = mcache.get(k); if (w == null) { ctx.font = font; w = ctx.measureText(text).width; if (mcache.size > 20000) mcache.clear(); mcache.set(k, w); } return w; };
  const fontOf = (st, zz) => { const f = st?.font || {}; return `${f.italic ? 'italic ' : ''}${f.bold ? 'bold ' : ''}${Math.max(1, (f.size || GS.DEFAULT_FONT.size) * 1.333 * zz).toFixed(2)}px ${GS.fontCss(f.name)}`; };
  G.fontOf = fontOf;

  // ------------------------------------------------------------------ conditional formatting
  function cfPrepare(s) {
    const prep = [];
    for (const rule of s.cf || []) {
      const p = { rule };
      if (rule.type === 'colorScale' || rule.type === 'dataBar' || rule.type === 'top10' || rule.type === 'aboveAverage' || rule.type === 'duplicates') {
        const nums = []; const counts = new Map();
        for (const g of rule.ranges) { const u = GS.used(s); for (let r = g.r1; r <= Math.min(g.r2, u.r2); r++) for (let c = g.c1; c <= Math.min(g.c2, u.c2); c++) { const v = GS.getCell(s, r, c)?.v; if (typeof v === 'number') nums.push(v); if (v != null && v !== '') counts.set(String(v).toLowerCase(), (counts.get(String(v).toLowerCase()) || 0) + 1); } }
        nums.sort((a, b) => a - b); p.min = nums[0]; p.max = nums[nums.length - 1]; p.nums = nums; p.counts = counts; p.avg = nums.reduce((a, b) => a + b, 0) / (nums.length || 1);
      }
      prep.push(p);
    }
    return prep;
  }
  const lerp = (a, b, t) => Math.round(a + (b - a) * t);
  const hexRgb = (h) => { const n = parseInt(h.replace('#', ''), 16); return [n >> 16 & 255, n >> 8 & 255, n & 255]; };
  const mix = (c1, c2, t) => { const a = hexRgb(c1), b = hexRgb(c2); return `rgb(${lerp(a[0], b[0], t)},${lerp(a[1], b[1], t)},${lerp(a[2], b[2], t)})`; };
  function cfApply(prep, s, r, c, cell) {
    let out = null; const v = cell?.v;
    for (const p of prep) {
      const R = p.rule; if (!R.ranges.some((g) => GS.inRange(g, r, c))) continue;
      let hitStyle = false;
      if (R.type === 'cellIs' && v != null && v !== '') {
        const a = num(R.values[0]), b = num(R.values[1]); const x = typeof v === 'number' ? v : v;
        hitStyle = { gt: x > a, lt: x < a, ge: x >= a, le: x <= a, eq: String(x).toLowerCase() === String(R.values[0]).toLowerCase() || x === a, ne: x !== a && String(x) !== String(R.values[0]), between: x >= Math.min(a, b) && x <= Math.max(a, b), notBetween: x < Math.min(a, b) || x > Math.max(a, b) }[R.op];
      } else if (R.type === 'text' && v != null) {
        const t = String(v).toLowerCase(), q = String(R.values[0] ?? '').toLowerCase();
        hitStyle = { contains: t.includes(q), notContains: !t.includes(q), begins: t.startsWith(q), ends: t.endsWith(q) }[R.op || 'contains'];
      } else if (R.type === 'blank') hitStyle = v == null || v === '';
      else if (R.type === 'notBlank') hitStyle = !(v == null || v === '');
      else if (R.type === 'formula') { const res = GS.calc.evalFormula(GS.shiftFormula(R.values[0].replace(/^=/, ''), r - R.ranges[0].r1, c - R.ranges[0].c1), s, r, c); hitStyle = res === true || (typeof res === 'number' && res !== 0); }
      else if (R.type === 'duplicates' && v != null && v !== '') hitStyle = (p.counts.get(String(v).toLowerCase()) || 0) > 1 === !R.unique;
      else if (R.type === 'top10' && typeof v === 'number') { const n = R.percent ? Math.max(1, Math.round(p.nums.length * R.rank / 100)) : R.rank; hitStyle = R.bottom ? v <= p.nums[Math.min(n, p.nums.length) - 1] : v >= p.nums[Math.max(0, p.nums.length - n)]; }
      else if (R.type === 'aboveAverage' && typeof v === 'number') hitStyle = R.below ? v < p.avg : v > p.avg;
      else if (R.type === 'colorScale' && typeof v === 'number' && p.max > p.min) {
        const t = (v - p.min) / (p.max - p.min); const cs = R.colors;
        out = { ...(out || {}), fill: cs.length === 3 ? (t < 0.5 ? mix(cs[0], cs[1], t * 2) : mix(cs[1], cs[2], (t - 0.5) * 2)) : mix(cs[0], cs[1], t) };
      } else if (R.type === 'dataBar' && typeof v === 'number') out = { ...(out || {}), bar: { t: p.max > p.min ? (v - Math.min(0, p.min)) / (p.max - Math.min(0, p.min)) : 1, color: R.colors?.[0] || '#638ec6' } };
      if (hitStyle) { out = { ...(out || {}), ...(R.style.fill ? { fill: R.style.fill } : {}), font: { ...(out?.font || {}), ...(R.style.font || {}) } }; if (R.stop) break; }
    }
    return out;
  }
  const num = (x) => (x == null || x === '' ? NaN : Number.isFinite(+x) ? +x : x);

  // ------------------------------------------------------------------ rendering
  let raf = 0;
  G.render = () => { if (!raf) raf = requestAnimationFrame(() => { raf = 0; draw(); }); };
  G.renderNow = () => { cancelAnimationFrame(raf); raf = 0; draw(); };
  G.chipColor = (cell, val) => {
    const map = cell?.dv?.colors; if (map && map[val]) return map[val];
    let h = 0; for (const ch of String(val)) h = (h * 31 + ch.charCodeAt(0)) >>> 0;
    const [bg, fg] = CHIP_COLORS[h % CHIP_COLORS.length].split(':'); return { bg, fg };
  };

  function draw() {
    if (!canvas) return;
    const s = sh(); const W = wrap.clientWidth, Hh = wrap.clientHeight; const zz = z();
    dpr = window.devicePixelRatio || 1;
    if (canvas.width !== Math.round(W * dpr) || canvas.height !== Math.round(Hh * dpr)) { canvas.width = Math.round(W * dpr); canvas.height = Math.round(Hh * dpr); canvas.style.width = `${W}px`; canvas.style.height = `${Hh}px`; }
    updateExtent();
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, W, Hh);
    const hw = hdrW(), hh = hdrH(); const fz = frozenPx(); const sc = scrollXY();
    const fzW = fz.x * zz, fzH = fz.y * zz;
    const prep = cfPrepare(s);
    // quadrants: [rowFrom,rowTo] x [colFrom,colTo] with clip rects
    const rStart = s.rows.indexAt(fz.y + sc.y), rEnd = s.rows.indexAt(fz.y + sc.y + (Hh - hh - fzH) / zz) + 1;
    const cStart = s.cols.indexAt(fz.x + sc.x), cEnd = s.cols.indexAt(fz.x + sc.x + (W - hw - fzW) / zz) + 1;
    const quads = [
      [rStart, rEnd, cStart, cEnd, hw + fzW, hh + fzH, W, Hh],
      ...(s.frozen.rows ? [[0, s.frozen.rows - 1, cStart, cEnd, hw + fzW, hh, W, hh + fzH]] : []),
      ...(s.frozen.cols ? [[rStart, rEnd, 0, s.frozen.cols - 1, hw, hh + fzH, hw + fzW, Hh]] : []),
      ...(s.frozen.rows && s.frozen.cols ? [[0, s.frozen.rows - 1, 0, s.frozen.cols - 1, hw, hh, hw + fzW, hh + fzH]] : []),
    ];
    for (const q of quads) drawQuad(s, prep, ...q);
    drawHeaders(s, W, Hh, hw, hh, rStart, rEnd, cStart, cEnd);
    drawSelection(s, hw, hh, W, Hh);
    if (s.frozen.rows) { ctx.fillStyle = '#b8b8b8'; ctx.fillRect(hw, hh + fzH - 0.5, W - hw, 1); }
    if (s.frozen.cols) { ctx.fillStyle = '#b8b8b8'; ctx.fillRect(hw + fzW - 0.5, hh, 1, Hh - hh); }
    GS.objects?.layout();
  }

  function drawQuad(s, prep, r1, r2, c1, c2, x1, y1, x2, y2) {
    if (x2 <= x1 || y2 <= y1) return;
    const zz = z();
    ctx.save(); ctx.beginPath(); ctx.rect(x1, y1, x2 - x1, y2 - y1); ctx.clip();
    ctx.textAlign = 'left'; ctx.textBaseline = 'alphabetic'; // headers leave these set to centre
    const rows = []; for (let r = r1; r <= r2 && r < GS.MAX_ROWS; r++) { const h = s.rows.size(r); if (h) rows.push([r, G.rowY(r), h * zz]); }
    const cols = []; for (let c = c1; c <= c2 && c < GS.MAX_COLS; c++) { const w = s.cols.size(c); if (w) cols.push([c, G.colX(c), w * zz]); }
    const merges = s.merges.filter((m) => m.r2 >= r1 && m.r1 <= r2 && m.c2 >= c1 && m.c1 <= c2);
    const inMerge = (r, c) => merges.some((m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2);
    // 1. fills
    for (const [r, y, h] of rows) for (const [c, x, w] of cols) {
      if (inMerge(r, c)) continue;
      const cell = GS.getCell(s, r, c); const cf = cell?.v != null || prep.length ? cfApply(prep, s, r, c, cell) : null;
      const fill = cf?.fill || cell?.s?.fill;
      if (fill) { ctx.fillStyle = fill; ctx.fillRect(x, y, w, h); }
      if (cf?.bar) { ctx.fillStyle = cf.bar.color; ctx.globalAlpha = 0.55; ctx.fillRect(x + 2, y + 3, Math.max(0, (w - 4) * Math.min(1, cf.bar.t)), h - 6); ctx.globalAlpha = 1; }
    }
    // 2. gridlines
    if (s.gridlines) {
      ctx.fillStyle = '#e1e1e1';
      for (const [, y, h] of rows) ctx.fillRect(x1, Math.round(y + h) - 1, x2 - x1, 1);
      for (const [, x, w] of cols) ctx.fillRect(Math.round(x + w) - 1, y1, 1, y2 - y1);
    }
    // 3. merged blocks (fill over gridlines)
    for (const m of merges) {
      const rc = G.cellRect(m.r1, m.c1); const cell = GS.getCell(s, m.r1, m.c1);
      ctx.fillStyle = cell?.s?.fill || '#ffffff'; ctx.fillRect(rc.x, rc.y, rc.w - 1, rc.h - 1);
    }
    // 4. text (with overflow into empty neighbours)
    for (const [r, y, h] of rows) {
      for (let i = 0; i < cols.length; i++) {
        const [c, x, w] = cols[i];
        if (inMerge(r, c)) continue;
        const cell = GS.getCell(s, r, c); if (!cell) continue;
        drawContent(s, prep, cell, r, c, x, y, w, h, cols, i, r1, c2);
      }
    }
    for (const m of merges) { const cell = GS.getCell(s, m.r1, m.c1); if (!cell) continue; const rc = G.cellRect(m.r1, m.c1); drawContent(s, prep, cell, m.r1, m.c1, rc.x, rc.y, rc.w, rc.h, null, 0); }
    // 5. borders
    const line = (b, xa, ya, xb, yb) => {
      if (!b || !b.style || b.style === 'none') return;
      ctx.strokeStyle = b.color || '#000'; ctx.lineWidth = b.style === 'thick' ? 3 : b.style === 'medium' || b.style === 'mediumDashed' ? 2 : 1;
      ctx.setLineDash(/dash/i.test(b.style) ? [4, 2] : /dot/i.test(b.style) || b.style === 'hair' ? [1, 2] : []);
      ctx.beginPath(); ctx.moveTo(xa, ya); ctx.lineTo(xb, yb); ctx.stroke();
      if (b.style === 'double') { ctx.beginPath(); const o = ya === yb ? 2 : 0, p = xa === xb ? 2 : 0; ctx.moveTo(xa + p, ya + o); ctx.lineTo(xb + p, yb + o); ctx.stroke(); }
    };
    for (const [r, y, h] of rows) for (const [c, x, w] of cols) {
      const cell = GS.getCell(s, r, c); const b = cell?.s?.border; if (!b) continue;
      const m = GS.mergeAt(s, r, c); const rc = m ? G.cellRect(m.r1, m.c1) : { x, y, w, h };
      const X1 = Math.round(rc.x) - 0.5, Y1 = Math.round(rc.y) - 0.5, X2 = Math.round(rc.x + rc.w) - 0.5, Y2 = Math.round(rc.y + rc.h) - 0.5;
      line(b.t, X1, Y1, X2, Y1); line(b.b, X1, Y2, X2, Y2); line(b.l, X1, Y1, X1, Y2); line(b.r, X2, Y1, X2, Y2);
    }
    ctx.setLineDash([]);
    ctx.restore();
  }

  function wrapLines(font, text, maxW) {
    const out = [];
    for (const para of String(text).split('\n')) {
      const words = para.split(/(\s+)/); let line = '';
      for (const wd of words) {
        const test = line + wd;
        if (measure(font, test) > maxW && line.trim()) { out.push(line.trimEnd()); line = wd.trimStart(); }
        else line = test;
        while (measure(font, line) > maxW && line.length > 1) { let k = line.length - 1; while (k > 1 && measure(font, line.slice(0, k)) > maxW) k--; out.push(line.slice(0, k)); line = line.slice(k); }
      }
      out.push(line);
    }
    return out;
  }

  function drawContent(s, prep, cell, r, c, x, y, w, h, cols, ci, r1, c2) {
    const zz = z(); const st = cell.s || {};
    const cf = prep.length ? cfApply(prep, s, r, c, cell) : null;
    const font = fontOf(cf?.font ? { ...st, font: { ...(st.font || {}), ...cf.font } } : st, zz);
    const color = cf?.font?.color || st.font?.color || '#000000';
    const dv = cell.dv;
    // checkbox
    if (dv?.type === 'checkbox') {
      const sz = Math.round(13 * zz); const bx = x + (w - sz) / 2, by = y + (h - sz) / 2; const on = cell.v === true || cell.v === dv.checked;
      ctx.lineWidth = 1.5; ctx.strokeStyle = on ? GREEN : '#616161'; ctx.fillStyle = on ? GREEN : '#fff';
      roundRect(bx, by, sz, sz, 2); ctx.fill(); ctx.stroke();
      if (on) { ctx.strokeStyle = '#fff'; ctx.lineWidth = 2; ctx.beginPath(); ctx.moveTo(bx + sz * 0.22, by + sz * 0.52); ctx.lineTo(bx + sz * 0.42, by + sz * 0.72); ctx.lineTo(bx + sz * 0.78, by + sz * 0.3); ctx.stroke(); }
      return;
    }
    let text = GS.calc.showFormulas && cell.f != null ? `=${cell.f}` : GS.formatValue(cell.v, st.numFmt);
    // dropdown chips (Google-style) for list validation
    if (dv?.type === 'list' && dv.chips !== false && dv.showArrow !== false) {
      ctx.font = font; const pad = 8 * zz; const arrowW = 14 * zz;
      if (text !== '') {
        const tw = Math.min(measure(font, text), w - pad * 2 - arrowW - 6 * zz);
        const chH = Math.min(h - 4, 18 * zz); const chW = tw + pad * 2 + arrowW; const cx = x + (w - chW) / 2, cy = y + (h - chH) / 2;
        const col = G.chipColor(cell, cell.v); ctx.fillStyle = col.bg; roundRect(cx, cy, chW, chH, chH / 2); ctx.fill();
        ctx.fillStyle = col.fg; ctx.textBaseline = 'middle'; ctx.textAlign = 'left';
        ctx.save(); ctx.beginPath(); ctx.rect(cx, cy, chW - arrowW, chH); ctx.clip(); ctx.fillText(text, cx + pad, cy + chH / 2 + 0.5); ctx.restore();
        drawArrow(cx + chW - arrowW + 2 * zz, cy + chH / 2, col.fg, zz);
      } else drawArrow(x + w - 14 * zz, y + h / 2, '#888', zz);
      return;
    }
    if (text === '' && !cell.note) return;
    const isNum = typeof cell.v === 'number' && !(GS.calc.showFormulas && cell.f != null);
    let align = st.align?.h || (isNum ? 'right' : typeof cell.v === 'boolean' || GS.isErr(cell.v) ? 'center' : 'left');
    if (align === 'general') align = isNum ? 'right' : 'left';
    const valign = st.align?.v || 'bottom';
    const pad = 3 * zz; const indent = (st.align?.indent || 0) * 9 * zz;
    ctx.font = font; ctx.fillStyle = cell.link ? '#0563c1' : (isNum && cell.v < 0 && /\[Red\]/i.test(st.numFmt || '') ? '#ff0000' : color);
    ctx.textBaseline = 'alphabetic';
    const fs = (st.font?.size || 11) * 1.333 * zz; const lineH = fs * 1.2;
    if (text !== '') {
      if (st.align?.wrap) {
        const lines = wrapLines(font, text, w - pad * 2 - indent);
        const total = lines.length * lineH;
        let ty = valign === 'top' ? y + fs + 2 * zz : valign === 'center' ? y + (h - total) / 2 + fs : y + h - total + fs - 3 * zz;
        ctx.save(); ctx.beginPath(); ctx.rect(x, y, w, h); ctx.clip();
        for (const ln of lines) { const tw = measure(font, ln); const tx = align === 'right' ? x + w - pad - tw : align === 'center' ? x + (w - tw) / 2 : x + pad + indent; ctx.fillText(ln, tx, ty); decorate(st, tx, ty, tw, zz); ty += lineH; }
        ctx.restore();
      } else {
        const tw = measure(font, text);
        if (isNum && tw > w - pad * 2 && !GS.calc.showFormulas) { text = '#'.repeat(Math.max(1, Math.floor((w - pad * 2) / measure(font, '#')))); }
        const tw2 = measure(font, text);
        const ty = valign === 'top' ? y + fs + 2 * zz : valign === 'center' ? y + h / 2 + fs * 0.35 : y + h - Math.max(4 * zz, fs * 0.24); // leave room for descenders (g, y, p)
        let clipX1 = x, clipX2 = x + w;
        if (!isNum && cols && tw2 > w - pad && (align === 'left' || align === 'right' || align === 'center')) {
          // overflow into empty neighbours (Excel behaviour)
          if (align !== 'right') { let j = ci + 1; while (j < cols.length && clipX2 - x - pad < tw2 + indent && GS.isEmpty(GS.getCell(s, r, cols[j][0])) && !GS.mergeAt(s, r, cols[j][0])) { coverGrid(s, r, cols[j], cols[j - 1], h, x, y); clipX2 = cols[j][1] + cols[j][2]; j++; } if (j >= cols.length && clipX2 - x < tw2) clipX2 = x + tw2 + pad * 2 + indent; }
          if (align !== 'left') { let j = ci - 1; while (j >= 0 && x + w - clipX1 - pad < tw2 && GS.isEmpty(GS.getCell(s, r, cols[j][0])) && !GS.mergeAt(s, r, cols[j][0])) { coverGrid(s, r, cols[j + 1], cols[j], h, x, y, true); clipX1 = cols[j][1]; j--; } }
        }
        const tx = align === 'right' ? x + w - pad - tw2 : align === 'center' ? x + (w - tw2) / 2 : x + pad + indent;
        ctx.save(); ctx.beginPath(); ctx.rect(clipX1, y, clipX2 - clipX1, h); ctx.clip();
        ctx.font = font; ctx.fillStyle = cell.link ? '#0563c1' : (isNum && cell.v < 0 && /\[Red\]/i.test(st.numFmt || '') ? '#ff0000' : color);
        ctx.fillText(text, tx, ty); decorate(cell.link ? { ...st, font: { ...(st.font || {}), underline: true } } : st, tx, ty, tw2, zz);
        ctx.restore();
      }
    }
    if (cell.note) { ctx.fillStyle = '#d13438'; ctx.beginPath(); ctx.moveTo(x + w - 7 * zz, y + 1); ctx.lineTo(x + w - 1, y + 1); ctx.lineTo(x + w - 1, y + 7 * zz); ctx.fill(); }
    if (cell.circ) { ctx.strokeStyle = '#d13438'; ctx.setLineDash([2, 2]); ctx.strokeRect(x + 1, y + 1, w - 3, h - 3); ctx.setLineDash([]); }
  }
  function coverGrid(s, r, col, prev, h, x, y) { // hide the gridline between overflowing text cells
    if (!s.gridlines) return; const cell = GS.getCell(s, r, col[0]); if (cell?.s?.fill) return;
    const lx = Math.round(Math.min(col[1], prev[1] + prev[2])) - 1; ctx.fillStyle = '#ffffff'; const yy = G.rowY(r); ctx.fillRect(lx, yy, 1, s.rows.size(r) * z() - 1);
  }
  function decorate(st, tx, ty, tw, zz) {
    const f = st.font || {};
    if (f.underline) ctx.fillRect(tx, ty + 2 * zz, tw, Math.max(1, zz));
    if (f.strike) ctx.fillRect(tx, ty - (f.size || 11) * 0.45 * zz, tw, Math.max(1, zz));
  }
  function roundRect(x, y, w, h, r) { ctx.beginPath(); ctx.moveTo(x + r, y); ctx.arcTo(x + w, y, x + w, y + h, r); ctx.arcTo(x + w, y + h, x, y + h, r); ctx.arcTo(x, y + h, x, y, r); ctx.arcTo(x, y, x + w, y, r); ctx.closePath(); }
  function drawArrow(x, y, color, zz) { ctx.fillStyle = color; ctx.beginPath(); ctx.moveTo(x, y - 2 * zz); ctx.lineTo(x + 8 * zz, y - 2 * zz); ctx.lineTo(x + 4 * zz, y + 2.5 * zz); ctx.closePath(); ctx.fill(); }

  function drawHeaders(s, W, Hh, hw, hh, rStart, rEnd, cStart, cEnd) {
    if (!s.headings) return;
    const zz = z(); const sel = selRanges();
    const colSel = (c) => sel.some((g) => c >= g.c1 && c <= g.c2); const rowSel = (r) => sel.some((g) => r >= g.r1 && r <= g.r2);
    const fullCol = (c) => sel.some((g) => c >= g.c1 && c <= g.c2 && g.r1 === 0 && g.r2 >= GS.MAX_ROWS - 1); const fullRow = (r) => sel.some((g) => r >= g.r1 && r <= g.r2 && g.c1 === 0 && g.c2 >= GS.MAX_COLS - 1);
    ctx.font = `${Math.round(11 * 1.25 * zz)}px 'Segoe UI', sans-serif`; ctx.textBaseline = 'middle'; ctx.textAlign = 'center';
    // column header
    ctx.fillStyle = '#f5f5f5'; ctx.fillRect(hw, 0, W - hw, hh);
    const colList = [...range(0, s.frozen.cols - 1), ...range(cStart, cEnd)];
    for (const c of colList) {
      const w = s.cols.size(c) * zz; if (!w) continue; const x = G.colX(c);
      if (c >= s.frozen.cols && x + w < hw + frozenPx().x * zz) continue;
      const on = colSel(c);
      if (on) { ctx.fillStyle = fullCol(c) ? '#107c41' : '#d3f0e0'; ctx.fillRect(x, 0, w, hh); if (!fullCol(c)) { ctx.fillStyle = GREEN; ctx.fillRect(x, hh - 2, w, 2); } }
      ctx.fillStyle = '#d4d4d4'; ctx.fillRect(Math.round(x + w) - 1, 0, 1, hh);
      ctx.fillStyle = fullCol(c) ? '#fff' : on ? '#0b5a2e' : '#444'; ctx.fillText(GS.colName(c), x + w / 2, hh / 2 + 1);
    }
    ctx.fillStyle = '#c8c8c8'; ctx.fillRect(hw, hh - 1, W - hw, 1);
    // row header
    ctx.fillStyle = '#f5f5f5'; ctx.fillRect(0, hh, hw, Hh - hh);
    ctx.textAlign = 'center';
    const rowList = [...range(0, s.frozen.rows - 1), ...range(rStart, rEnd)];
    for (const r of rowList) {
      const h = s.rows.size(r) * zz; if (!h) continue; const y = G.rowY(r);
      if (r >= s.frozen.rows && y + h < hh + frozenPx().y * zz) continue;
      const on = rowSel(r);
      if (on) { ctx.fillStyle = fullRow(r) ? '#107c41' : '#d3f0e0'; ctx.fillRect(0, y, hw, h); if (!fullRow(r)) { ctx.fillStyle = GREEN; ctx.fillRect(hw - 2, y, 2, h); } }
      ctx.fillStyle = '#d4d4d4'; ctx.fillRect(0, Math.round(y + h) - 1, hw, 1);
      ctx.fillStyle = fullRow(r) ? '#fff' : on ? '#0b5a2e' : '#444'; ctx.fillText(String(r + 1), hw / 2, y + h / 2 + 1);
      if (s.filter && r === s.filter.r1) { /* filter buttons drawn by drawFilterButtons */ }
    }
    ctx.fillStyle = '#c8c8c8'; ctx.fillRect(hw - 1, hh, 1, Hh - hh);
    // corner
    ctx.fillStyle = '#f5f5f5'; ctx.fillRect(0, 0, hw, hh); ctx.fillStyle = '#bdbdbd'; ctx.beginPath(); ctx.moveTo(hw - 4, hh - 14 * zz); ctx.lineTo(hw - 4, hh - 4); ctx.lineTo(hw - 14 * zz, hh - 4); ctx.fill();
    ctx.fillStyle = '#c8c8c8'; ctx.fillRect(hw - 1, 0, 1, hh); ctx.fillRect(0, hh - 1, hw, 1);
    drawFilterButtons(s, zz);
  }
  const range = (a, b) => { const o = []; for (let i = a; i <= b; i++) o.push(i); return o; };
  function drawFilterButtons(s, zz) {
    if (!s.filter) return;
    const f = s.filter; const y = G.rowY(f.r1); const h = s.rows.size(f.r1) * zz; if (y + h < hdrH()) return;
    for (let c = f.c1; c <= f.c2; c++) {
      const w = s.cols.size(c) * zz; if (!w) continue; const x = G.colX(c); if (x + w < hdrW()) continue;
      const bs = Math.min(16 * zz, h - 4); const bx = x + w - bs - 3, by = y + (h - bs) / 2;
      const active = f.crit?.[c];
      ctx.fillStyle = '#fff'; ctx.strokeStyle = '#a0a0a0'; ctx.lineWidth = 1; ctx.fillRect(bx, by, bs, bs); ctx.strokeRect(bx + 0.5, by + 0.5, bs - 1, bs - 1);
      ctx.fillStyle = active ? GREEN : '#555';
      if (active) { ctx.beginPath(); ctx.moveTo(bx + bs * 0.2, by + bs * 0.25); ctx.lineTo(bx + bs * 0.8, by + bs * 0.25); ctx.lineTo(bx + bs * 0.56, by + bs * 0.55); ctx.lineTo(bx + bs * 0.56, by + bs * 0.8); ctx.lineTo(bx + bs * 0.44, by + bs * 0.72); ctx.lineTo(bx + bs * 0.44, by + bs * 0.55); ctx.fill(); }
      else drawArrow(bx + bs / 2 - 4 * zz, by + bs / 2, '#555', zz);
    }
  }

  const selRanges = G.selRanges = () => { const s = sh(); return [...G.extra.map(GS.norm), GS.norm(s.sel)]; };
  function drawSelection(s, hw, hh, W, Hh) {
    const zz = z();
    ctx.save(); ctx.beginPath(); ctx.rect(hw, hh, W - hw, Hh - hh); ctx.clip();
    const all = selRanges();
    const rectOf = (g) => {
      const r2 = Math.min(g.r2, GS.MAX_ROWS - 1), c2 = Math.min(g.c2, GS.MAX_COLS - 1);
      const x1 = G.colX(g.c1), y1 = G.rowY(g.r1);
      const x2 = g.c2 >= GS.MAX_COLS - 1 ? W : G.colX(c2) + s.cols.size(c2) * zz; const y2 = g.r2 >= GS.MAX_ROWS - 1 ? Hh : G.rowY(r2) + s.rows.size(r2) * zz;
      return { x: x1, y: y1, w: x2 - x1, h: y2 - y1 };
    };
    // tint the selection but leave the active cell untouched (like Excel), so its text and any
    // text overflowing into it from a neighbour stay exactly as the grid drew them
    const ar = s.sel.ar, ac = s.sel.ac; const arc = G.cellRect(ar, ac);
    const cur = rectOf(expandMerges(s, GS.norm(s.sel)));
    ctx.save(); ctx.beginPath(); ctx.rect(0, 0, W, Hh); ctx.rect(arc.x, arc.y, arc.w, arc.h); ctx.clip('evenodd');
    ctx.fillStyle = 'rgba(16,124,65,0.12)';
    for (const g of all) { const rc = rectOf(expandMerges(s, g)); ctx.fillRect(rc.x, rc.y, rc.w, rc.h); }
    ctx.restore();
    // borders
    ctx.strokeStyle = GREEN; ctx.lineWidth = 2;
    ctx.strokeRect(Math.round(cur.x) - 0.5, Math.round(cur.y) - 0.5, Math.round(cur.w), Math.round(cur.h));
    for (const g of G.extra) { const rc = rectOf(expandMerges(s, GS.norm(g))); ctx.lineWidth = 1; ctx.strokeRect(Math.round(rc.x) + 0.5, Math.round(rc.y) + 0.5, rc.w - 1, rc.h - 1); }
    // fill handle
    if (!G.editing && !G.extra.length) { ctx.fillStyle = '#fff'; ctx.fillRect(cur.x + cur.w - 5, cur.y + cur.h - 5, 8, 8); ctx.fillStyle = GREEN; ctx.fillRect(cur.x + cur.w - 4, cur.y + cur.h - 4, 6, 6); }
    // fill drag preview
    if (drag?.mode === 'fill' && drag.target) { const rc = rectOf(drag.target); ctx.setLineDash([3, 2]); ctx.strokeStyle = '#555'; ctx.lineWidth = 1; ctx.strokeRect(rc.x + 0.5, rc.y + 0.5, rc.w - 1, rc.h - 1); ctx.setLineDash([]); }
    // copy marquee
    if (G.clipSrc && G.clipSrc.sid === s.id) { const rc = rectOf(G.clipSrc.g); ctx.setLineDash([4, 3]); ctx.lineDashOffset = -(performance.now() / 60) % 14; ctx.strokeStyle = GREEN; ctx.lineWidth = 1.5; ctx.strokeRect(rc.x + 1, rc.y + 1, rc.w - 2, rc.h - 2); ctx.setLineDash([]); }
    // formula reference highlights while editing
    if (G.editing?.refs) G.editing.refs.forEach((g, i) => { const rc = rectOf(g); const col = REF_COLORS[i % REF_COLORS.length]; ctx.strokeStyle = col; ctx.lineWidth = 2; ctx.strokeRect(rc.x + 0.5, rc.y + 0.5, rc.w - 1, rc.h - 1); ctx.fillStyle = col + '22'; ctx.fillRect(rc.x, rc.y, rc.w, rc.h); });
    ctx.restore();
  }
  const REF_COLORS = ['#4472c4', '#c0504d', '#9b59b6', '#00a3a3', '#e67e22', '#2e7d32', '#ad1457'];
  function expandMerges(s, g) {
    let out = { ...g }; let changed = true;
    while (changed) { changed = false; for (const m of s.merges) { if (m.r2 >= out.r1 && m.r1 <= out.r2 && m.c2 >= out.c1 && m.c1 <= out.c2) { const n = { r1: Math.min(out.r1, m.r1), c1: Math.min(out.c1, m.c1), r2: Math.max(out.r2, m.r2), c2: Math.max(out.c2, m.c2) }; if (n.r1 !== out.r1 || n.c1 !== out.c1 || n.r2 !== out.r2 || n.c2 !== out.c2) { out = n; changed = true; } } } }
    return out;
  }
  G.expandMerges = expandMerges;

  function updateExtent() {
    const s = sh(); const u = GS.used(s); const zz = z();
    const needR = Math.max(u.r2 + 200, s.sel.r2 + 60, s.rows.indexAt((scroller.scrollTop + scroller.clientHeight * 2) / zz) + 50, 1000);
    const needC = Math.max(u.c2 + 30, s.sel.c2 + 20, s.cols.indexAt((scroller.scrollLeft + scroller.clientWidth * 2) / zz) + 20, 60);
    extentR = Math.min(GS.MAX_ROWS, needR); extentC = Math.min(GS.MAX_COLS, needC);
    const w = Math.ceil(hdrW() + s.cols.pos(extentC) * zz), h = Math.ceil(hdrH() + s.rows.pos(extentR) * zz);
    if (spacer.style.width !== `${w}px`) spacer.style.width = `${w}px`;
    if (spacer.style.height !== `${h}px`) spacer.style.height = `${h}px`;
  }

  // ------------------------------------------------------------------ selection API
  G.select = (r1, c1, r2 = r1, c2 = c1, opts = {}) => {
    const s = sh(); if (G.editing) G.commit();
    r1 = clampR(r1); r2 = clampR(r2); c1 = clampC(c1); c2 = clampC(c2);
    const ar = opts.ar ?? r1, ac = opts.ac ?? c1;
    s.sel = { r1, c1, r2, c2, ar, ac };
    if (!opts.keepExtra) G.extra = [];
    if (!opts.noScroll) G.ensureVisible(opts.focusR ?? (opts.extendR ?? ar), opts.focusC ?? (opts.extendC ?? ac));
    G.render(); GS.onSelection?.();
  };
  const clampR = (r) => Math.max(0, Math.min(GS.MAX_ROWS - 1, r));
  const clampC = (c) => Math.max(0, Math.min(GS.MAX_COLS - 1, c));
  G.ensureVisible = (r, c) => {
    const s = sh(); const zz = z(); const fz = frozenPx();
    const vw = scroller.clientWidth - hdrW() - fz.x * zz, vh = scroller.clientHeight - hdrH() - fz.y * zz;
    if (r >= s.frozen.rows) { const top = (s.rows.pos(r) - fz.y) * zz, bottom = top + s.rows.size(r) * zz; if (top < scroller.scrollTop) scroller.scrollTop = top; else if (bottom > scroller.scrollTop + vh) scroller.scrollTop = bottom - vh; }
    if (c >= s.frozen.cols) { const left = (s.cols.pos(c) - fz.x) * zz, right = left + s.cols.size(c) * zz; if (left < scroller.scrollLeft) scroller.scrollLeft = left; else if (right > scroller.scrollLeft + vw) scroller.scrollLeft = Math.max(0, right - vw); }
  };
  G.focus = () => scroller?.focus({ preventScroll: true });
  G.syncScroll = () => { const s = sh(); scroller.scrollLeft = (s.scroll?.x || 0) * z(); scroller.scrollTop = (s.scroll?.y || 0) * z(); };

  // keyboard navigation helpers
  const nextVisible = (axis, i, d, max) => { let j = i + d; while (j >= 0 && j < max && axis.size(j) === 0) j += d; return Math.max(0, Math.min(max - 1, j)); };
  function edge(s, r, c, dr, dc) { // Ctrl+arrow: jump to the edge of a data block
    const filled = (rr, cc) => !GS.isEmpty(GS.getCell(s, rr, cc));
    const maxR = GS.MAX_ROWS - 1, maxC = GS.MAX_COLS - 1; const u = GS.used(s);
    let rr = r, cc = c;
    const inb = (a, b) => a >= 0 && b >= 0 && a <= maxR && b <= maxC;
    const step = () => { rr += dr; cc += dc; };
    if (filled(r, c) && inb(r + dr, c + dc) && filled(r + dr, c + dc)) { while (inb(rr + dr, cc + dc) && filled(rr + dr, cc + dc)) step(); return [rr, cc]; }
    step(); while (inb(rr, cc) && !filled(rr, cc)) { if ((dr > 0 && rr > u.r2) || (dc > 0 && cc > u.c2)) return [dr ? maxR : r, dc ? maxC : c]; step(); }
    if (!inb(rr, cc)) return [Math.max(0, Math.min(maxR, rr)), Math.max(0, Math.min(maxC, cc))];
    return [rr, cc];
  }
  function move(dr, dc, extend, jump) {
    const s = sh(); const sel = s.sel;
    if (extend) {
      // move the far corner
      let fr = sel.ar === sel.r1 ? sel.r2 : sel.r1, fc = sel.ac === sel.c1 ? sel.c2 : sel.c1;
      if (jump) [fr, fc] = edge(s, fr, fc, dr, dc); else { if (dr) fr = nextVisible(s.rows, fr, dr, GS.MAX_ROWS); if (dc) fc = nextVisible(s.cols, fc, dc, GS.MAX_COLS); }
      const g = expandMerges(s, GS.norm({ r1: sel.ar, c1: sel.ac, r2: fr, c2: fc }));
      G.select(g.r1, g.c1, g.r2, g.c2, { ar: sel.ar, ac: sel.ac, focusR: fr, focusC: fc });
      return;
    }
    let r = sel.ar, c = sel.ac;
    const m = GS.mergeAt(s, r, c);
    if (jump) [r, c] = edge(s, r, c, dr, dc);
    else { if (dr) r = nextVisible(s.rows, dr > 0 && m ? m.r2 : r, dr, GS.MAX_ROWS); if (dc) c = nextVisible(s.cols, dc > 0 && m ? m.c2 : c, dc, GS.MAX_COLS); }
    const m2 = GS.mergeAt(s, r, c); if (m2) { r = m2.r1; c = m2.c1; G.select(m2.r1, m2.c1, m2.r2, m2.c2, { ar: r, ac: c }); return; }
    G.select(r, c);
  }
  // Enter/Tab move inside a multi-cell selection
  function moveInSel(dr, dc) {
    const s = sh(); const g = GS.norm(s.sel);
    if (g.r1 === g.r2 && g.c1 === g.c2) { move(dr, dc); return; }
    let r = s.sel.ar, c = s.sel.ac;
    if (dc) { c += dc; if (c > g.c2) { c = g.c1; r++; } if (c < g.c1) { c = g.c2; r--; } if (r > g.r2) r = g.r1; if (r < g.r1) r = g.r2; }
    else { r += dr; if (r > g.r2) { r = g.r1; c++; } if (r < g.r1) { r = g.r2; c--; } if (c > g.c2) c = g.c1; if (c < g.c1) c = g.c2; }
    s.sel.ar = r; s.sel.ac = c; G.ensureVisible(r, c); G.render(); GS.onSelection?.();
  }

  // ------------------------------------------------------------------ in-cell editing
  G.startEdit = (initial, opts = {}) => {
    const s = sh(); if (GS.readOnly) { GS.toast(GS.readOnlyReason || 'This workbook is read-only.'); return; }
    if (s.protected) { GS.toast('The cell you are trying to change is on a protected sheet. To make a change, unprotect the sheet (Review > Unprotect Sheet).'); return; }
    const r = s.sel.ar, c = s.sel.ac; const cell = GS.getCell(s, r, c);
    if (cell?.dv?.type === 'checkbox') { GS.ops.toggleCheckbox(r, c); return; }
    const current = cell ? (cell.f != null ? `=${cell.f}` : rawText(cell)) : '';
    G.editing = { r, c, sid: s.id, mode: initial != null ? 'enter' : 'edit', original: current };
    editor.value = initial != null ? initial : current;
    positionEditor(); editor.classList.remove('hidden');
    editor.focus(); const L = editor.value.length; editor.setSelectionRange(L, L);
    GS.onEditChange?.(editor.value); updateRefHighlights(); G.render();
    if (initial != null) GS.autocomplete?.(editor);
  };
  function rawText(cell) {
    const v = cell.v; const fmt = cell.s?.numFmt;
    if (typeof v === 'number' && GS.isDateFmt(fmt)) { const has = (re) => re.test(fmt.replace(/"[^"]*"/g, '')); const d = GS.serialToDate(v); const date = `${String(d.getUTCDate()).padStart(2, '0')}.${String(d.getUTCMonth() + 1).padStart(2, '0')}.${d.getUTCFullYear()}`; const us = `${d.getUTCMonth() + 1}/${d.getUTCDate()}/${d.getUTCFullYear()}`; const time = `${d.getUTCHours()}:${String(d.getUTCMinutes()).padStart(2, '0')}:${String(d.getUTCSeconds()).padStart(2, '0')}`; const dPart = GS.locale.dayFirst ? date : us; return v < 1 && !has(/[dy]/i) ? time : has(/h/i) ? `${dPart} ${time}` : dPart; }
    if (typeof v === 'number' && /%/.test(fmt || '')) return `${GS.numberToEdit(+(v * 100).toPrecision(12))}%`;
    if (typeof v === 'number') return GS.numberToEdit(v);
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (GS.isErr(v)) return v.e;
    return v == null ? '' : String(v);
  }
  G.rawText = rawText;
  function positionEditor() {
    if (!G.editing) return;
    const s = sh(); const { r, c } = G.editing; const rc = G.cellRect(r, c); const cell = GS.getCell(s, r, c); const st = cell?.s || {};
    editor.style.font = fontOf(st, z()); editor.style.color = st.font?.color || '#000';
    editor.style.background = st.fill || '#fff'; editor.style.textAlign = st.align?.h === 'center' || st.align?.h === 'right' ? st.align.h : 'left';
    editor.style.left = `${rc.x}px`; editor.style.top = `${rc.y}px`;
    editor.style.minWidth = `${rc.w}px`; editor.style.minHeight = `${rc.h}px`;
    editor.style.height = 'auto'; editor.style.width = 'auto';
    const lines = editor.value.split('\n'); const fnt = fontOf(st, z());
    const wantW = Math.max(rc.w, Math.min(wrap.clientWidth - rc.x - 8, Math.max(...lines.map((l) => measure(fnt, l))) + 16));
    editor.style.width = `${st.align?.wrap ? rc.w : wantW}px`;
    editor.style.height = `${Math.max(rc.h, editor.scrollHeight)}px`;
  }
  G.positionEditor = positionEditor;
  G.editorValue = () => editor.value;
  G.setEditorValue = (v, caret) => { editor.value = v; if (caret != null) editor.setSelectionRange(caret, caret); positionEditor(); updateRefHighlights(); };
  G.commit = (dr = 0, dc = 0) => {
    if (!G.editing) return;
    const e = G.editing; const text = editor.value; G.editing = null;
    editor.classList.add('hidden'); GS.closeAutocomplete?.();
    const s = GS.wb.sheets.find((x) => x.id === e.sid) || sh();
    if (text !== e.original) GS.ops.enterValue(s, e.r, e.c, text);
    G.render(); G.focus();
    if (dr || dc) moveInSel(dr, dc);
    GS.onSelection?.();
  };
  G.cancel = () => { if (!G.editing) return; G.editing = null; editor.classList.add('hidden'); GS.closeAutocomplete?.(); G.render(); G.focus(); GS.onSelection?.(); };
  G.isFormulaEditing = () => G.editing && editor.value.startsWith('=');
  // a reference can be inserted at the caret (after an operator, '(' or ',')
  const canInsertRef = () => { if (!G.isFormulaEditing()) return false; const pos = editor.selectionStart; const before = editor.value.slice(0, pos).replace(/(\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?|'[^']*'![A-Z$\d:]+|[A-Za-z_][\w.]*![A-Z$\d:]+)$/, ''); return /[=(,+\-*/^&<>:;]\s*$/.test(before); };
  let refAnchor = null;
  function insertRef(g, sheetName) {
    const pos = editor.selectionStart; let before = editor.value.slice(0, pos); const after = editor.value.slice(editor.selectionEnd);
    before = before.replace(/((?:'[^']*'|[A-Za-z_][\w.]*)!)?\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?$/, '');
    const ref = `${sheetName && sheetName !== GS.wb.sheets.find((x) => x.id === G.editing.sid)?.name ? `${GS.quoteSheet(sheetName)}!` : ''}${GS.rangeAddr(g)}`;
    editor.value = before + ref + after; const p = (before + ref).length; editor.setSelectionRange(p, p);
    positionEditor(); GS.onEditChange?.(editor.value); updateRefHighlights(); G.render();
  }
  function updateRefHighlights() {
    if (!G.editing) return; const v = editor.value;
    if (!v.startsWith('=')) { G.editing.refs = null; return; }
    const out = []; v.replace(/("(?:[^"]|"")*")|((?:'[^']+'|[A-Za-z_][\w.]*)!)?\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?(?![\w(])/g, (m, str, sheet, c1, r1, c2, r2) => {
      if (str || sheet) return m; const a = GS.parseAddr(`${c1}${r1}`); if (!a) return m;
      const b = c2 ? GS.parseAddr(`${c2}${r2}`) : a; out.push(GS.norm({ r1: a.r, c1: a.c, r2: b.r, c2: b.c })); return m;
    });
    G.editing.refs = out;
  }
  G.updateRefHighlights = () => { updateRefHighlights(); G.render(); };

  // ------------------------------------------------------------------ mouse
  let drag = null;
  function onDown(e) {
    if (e.button === 1) return;
    const rect = wrap.getBoundingClientRect(); const x = e.clientX - rect.left, y = e.clientY - rect.top;
    if (x > scroller.clientWidth || y > scroller.clientHeight) return; // scrollbars
    GS.closePopups();
    const h = hit(x, y); const s = sh();
    if (e.button === 2) { // right click: keep selection if inside it
      if (h.area === 'cell' && !selRanges().some((g) => GS.inRange(g, h.r, h.c))) G.select(h.r, h.c);
      if (h.area === 'colhdr' && !selRanges().some((g) => h.c >= g.c1 && h.c <= g.c2 && g.r1 === 0 && g.r2 >= GS.MAX_ROWS - 1)) G.select(0, h.c, GS.MAX_ROWS - 1, h.c, { ar: s.rows.indexAt(scrollXY().y), noScroll: true });
      if (h.area === 'rowhdr' && !selRanges().some((g) => h.r >= g.r1 && h.r <= g.r2 && g.c1 === 0 && g.c2 >= GS.MAX_COLS - 1)) G.select(h.r, 0, h.r, GS.MAX_COLS - 1, { ac: s.cols.indexAt(scrollXY().x), noScroll: true });
      return;
    }
    e.preventDefault();
    if (h.area === 'corner') { G.select(0, 0, GS.MAX_ROWS - 1, GS.MAX_COLS - 1, { ar: s.sel.ar, ac: s.sel.ac, noScroll: true }); G.focus(); return; }
    if (h.area === 'colhdr' && h.edge != null) { drag = { mode: 'colsize', c: h.edge, start: e.clientX, size: s.cols.size(h.edge) }; return; }
    if (h.area === 'rowhdr' && h.edge != null) { drag = { mode: 'rowsize', r: h.edge, start: e.clientY, size: s.rows.size(h.edge) }; return; }
    if (G.isFormulaEditing() && h.area === 'cell' && (canInsertRef() || refAnchor)) {
      refAnchor = { r: h.r, c: h.c }; insertRef({ r1: h.r, c1: h.c, r2: h.r, c2: h.c }, s.name); drag = { mode: 'ref', r: h.r, c: h.c }; return;
    }
    if (G.editing) G.commit();
    if (h.area === 'colhdr') { const ar = s.rows.indexAt(scrollXY().y + frozenPx().y); if (e.shiftKey) { const c0 = s.sel.ac; G.select(0, Math.min(c0, h.c), GS.MAX_ROWS - 1, Math.max(c0, h.c), { ar: s.sel.ar, ac: c0, noScroll: true }); } else G.select(0, h.c, GS.MAX_ROWS - 1, h.c, { ar: Math.max(0, ar), ac: h.c, noScroll: true, keepExtra: e.ctrlKey }); if (e.ctrlKey) pushExtra(); drag = { mode: 'cols', c0: e.shiftKey ? s.sel.ac : h.c }; G.focus(); return; }
    if (h.area === 'rowhdr') { const ac = s.cols.indexAt(scrollXY().x + frozenPx().x); if (e.shiftKey) { const r0 = s.sel.ar; G.select(Math.min(r0, h.r), 0, Math.max(r0, h.r), GS.MAX_COLS - 1, { ar: r0, ac: s.sel.ac, noScroll: true }); } else G.select(h.r, 0, h.r, GS.MAX_COLS - 1, { ar: h.r, ac: Math.max(0, ac), noScroll: true, keepExtra: e.ctrlKey }); drag = { mode: 'rows', r0: e.shiftKey ? s.sel.ar : h.r }; G.focus(); return; }
    // cell area
    const cur = expandMerges(s, GS.norm(s.sel)); const crc = { x: G.colX(cur.c1), y: G.rowY(cur.r1) };
    const fx = G.colX(cur.c2) + s.cols.size(cur.c2) * z(), fy = G.rowY(cur.r2) + s.rows.size(cur.r2) * z();
    if (Math.abs(x - fx) <= 5 && Math.abs(y - fy) <= 5 && !G.extra.length) { drag = { mode: 'fill', src: cur, target: null }; return; }
    void crc;
    // filter button / dropdown arrow / checkbox
    if (s.filter && h.r === s.filter.r1 && h.c >= s.filter.c1 && h.c <= s.filter.c2) { const rc = G.cellRect(h.r, h.c); if (x > rc.x + rc.w - 20 * z()) { G.select(h.r, h.c); GS.ops.filterMenu(h.c, { x: e.clientX, y: e.clientY }); return; } }
    const cell = GS.getCell(s, h.r, h.c);
    if (cell?.dv?.type === 'checkbox') { G.select(h.r, h.c); GS.ops.toggleCheckbox(h.r, h.c); G.focus(); return; }
    if (cell?.dv?.type === 'list' && cell.dv.showArrow !== false) { const rc = G.cellRect(h.r, h.c); G.select(h.r, h.c); if (x > rc.x + rc.w * 0.5 - 40 || GS.isEmpty(cell)) { G.dropdown(h.r, h.c); } G.focus(); return; }
    if (cell?.link && (e.ctrlKey || e.metaKey)) { GS.ops.openLink(cell.link); return; }
    if (e.shiftKey) { const g = expandMerges(s, GS.norm({ r1: s.sel.ar, c1: s.sel.ac, r2: h.r, c2: h.c })); G.select(g.r1, g.c1, g.r2, g.c2, { ar: s.sel.ar, ac: s.sel.ac, noScroll: true }); }
    else { if (e.ctrlKey) pushExtra(); const m = GS.mergeAt(s, h.r, h.c); if (m) G.select(m.r1, m.c1, m.r2, m.c2, { ar: m.r1, ac: m.c1, noScroll: true, keepExtra: e.ctrlKey }); else G.select(h.r, h.c, h.r, h.c, { noScroll: true, keepExtra: e.ctrlKey }); }
    drag = { mode: 'cells', ar: s.sel.ar, ac: s.sel.ac };
    G.focus();
  }
  const pushExtra = () => { G.extra.push({ ...sh().sel }); };
  function onMove(e) {
    const rect = wrap.getBoundingClientRect(); const x = e.clientX - rect.left, y = e.clientY - rect.top;
    if (!drag) {
      if (x > scroller.clientWidth || y > scroller.clientHeight) { scroller.style.cursor = ''; return; }
      const h = hit(x, y); let cur = 'cell';
      if (h.area === 'colhdr') cur = h.edge != null ? 'col-resize' : 'url("data:image/svg+xml,%3Csvg xmlns=\'http://www.w3.org/2000/svg\' width=\'16\' height=\'16\'%3E%3Cpath d=\'M8 15 L3 8 H6 V1 H10 V8 H13 Z\' fill=\'%23000\' stroke=\'%23fff\'/%3E%3C/svg%3E") 8 15, s-resize';
      else if (h.area === 'rowhdr') cur = h.edge != null ? 'row-resize' : 'url("data:image/svg+xml,%3Csvg xmlns=\'http://www.w3.org/2000/svg\' width=\'16\' height=\'16\'%3E%3Cpath d=\'M15 8 L8 3 V6 H1 V10 H8 V13 Z\' fill=\'%23000\' stroke=\'%23fff\'/%3E%3C/svg%3E") 15 8, e-resize';
      else if (h.area === 'corner') cur = 'default';
      else {
        const s = sh(); const g = expandMerges(s, GS.norm(s.sel)); const fx = G.colX(g.c2) + s.cols.size(g.c2) * z(), fy = G.rowY(g.r2) + s.rows.size(g.r2) * z();
        if (Math.abs(x - fx) <= 5 && Math.abs(y - fy) <= 5) cur = 'crosshair';
        else { const cell = GS.getCell(s, h.r, h.c); if (cell?.dv?.type === 'checkbox' || cell?.dv?.type === 'list') cur = 'pointer'; else if (cell?.link) cur = e.ctrlKey ? 'pointer' : 'cell'; else cur = 'cell'; }
        if (cur === 'cell') cur = 'url("data:image/svg+xml,%3Csvg xmlns=\'http://www.w3.org/2000/svg\' width=\'20\' height=\'20\'%3E%3Cpath d=\'M7 1h6v6h6v6h-6v6H7v-6H1V7h6z\' fill=\'%23fff\' stroke=\'%23333\' stroke-width=\'1\'/%3E%3C/svg%3E") 10 10, cell';
        GS.showNoteTip?.(h, e);
      }
      scroller.style.cursor = cur; return;
    }
    autoScroll(x, y);
    const s = sh(); const h = hit(Math.max(hdrW() + 1, x), Math.max(hdrH() + 1, y));
    if (drag.mode === 'colsize') { const w = Math.max(0, drag.size + (e.clientX - drag.start) / z()); s.cols.set(drag.c, w); drag.w = w; GS.showSizeTip?.(e, `Width: ${(w / 7).toFixed(2)} (${Math.round(w)} pixels)`); G.render(); return; }
    if (drag.mode === 'rowsize') { const hh = Math.max(0, drag.size + (e.clientY - drag.start) / z()); s.rows.set(drag.r, hh); drag.h = hh; GS.showSizeTip?.(e, `Height: ${(hh * 0.75).toFixed(2)} (${Math.round(hh)} pixels)`); G.render(); return; }
    if (drag.mode === 'cols') { G.select(0, Math.min(drag.c0, h.c), GS.MAX_ROWS - 1, Math.max(drag.c0, h.c), { ar: s.sel.ar, ac: drag.c0, noScroll: true, keepExtra: true }); return; }
    if (drag.mode === 'rows') { G.select(Math.min(drag.r0, h.r), 0, Math.max(drag.r0, h.r), GS.MAX_COLS - 1, { ar: drag.r0, ac: s.sel.ac, noScroll: true, keepExtra: true }); return; }
    if (drag.mode === 'cells') { const g = expandMerges(s, GS.norm({ r1: drag.ar, c1: drag.ac, r2: h.r, c2: h.c })); s.sel = { ...g, ar: drag.ar, ac: drag.ac }; G.render(); GS.onSelection?.(); return; }
    if (drag.mode === 'ref') { const g = GS.norm({ r1: refAnchor.r, c1: refAnchor.c, r2: h.r, c2: h.c }); insertRef(g, s.name); return; }
    if (drag.mode === 'fill') {
      const g = drag.src; let t;
      const dr = h.r > g.r2 ? h.r - g.r2 : h.r < g.r1 ? h.r - g.r1 : 0; const dc = h.c > g.c2 ? h.c - g.c2 : h.c < g.c1 ? h.c - g.c1 : 0;
      if (Math.abs(dr) >= Math.abs(dc) && dr) t = dr > 0 ? { ...g, r2: h.r } : { ...g, r1: h.r };
      else if (dc) t = dc > 0 ? { ...g, c2: h.c } : { ...g, c1: h.c };
      drag.target = t || null; G.render();
    }
  }
  function onUp(e) {
    if (!drag) return;
    const d = drag; drag = null; stopAutoScroll(); GS.hideSizeTip?.();
    const s = sh();
    if (d.mode === 'colsize' && d.w != null) { const w = d.w; s.cols.set(d.c, d.size); GS.ops.setColWidth(colsForResize(d.c), w); }
    else if (d.mode === 'rowsize' && d.h != null) { const hh = d.h; s.rows.set(d.r, d.size); GS.ops.setRowHeight(rowsForResize(d.r), hh); }
    else if (d.mode === 'fill' && d.target) { GS.ops.fill(d.src, d.target); G.select(d.target.r1, d.target.c1, d.target.r2, d.target.c2, { ar: s.sel.ar, ac: s.sel.ac, noScroll: true }); }
    else if (d.mode === 'ref') { editor.focus(); }
    G.render(); GS.onSelection?.();
    void e;
  }
  const colsForResize = (c) => { const g = GS.norm(sh().sel); return g.r1 === 0 && g.r2 >= GS.MAX_ROWS - 1 && c >= g.c1 && c <= g.c2 ? range(g.c1, g.c2) : [c]; };
  const rowsForResize = (r) => { const g = GS.norm(sh().sel); return g.c1 === 0 && g.c2 >= GS.MAX_COLS - 1 && r >= g.r1 && r <= g.r2 ? range(g.r1, g.r2) : [r]; };
  let asT = null;
  function autoScroll(x, y) {
    const W = scroller.clientWidth, Hh = scroller.clientHeight; let dx = 0, dy = 0;
    if (x > W - 10) dx = 20; else if (x < hdrW() && drag?.mode !== 'rows') dx = -20;
    if (y > Hh - 10) dy = 20; else if (y < hdrH() && drag?.mode !== 'cols') dy = -20;
    clearInterval(asT); asT = null;
    if ((dx || dy) && drag && !/size/.test(drag.mode)) asT = setInterval(() => { scroller.scrollLeft += dx; scroller.scrollTop += dy; }, 30);
  }
  const stopAutoScroll = () => { clearInterval(asT); asT = null; };
  function onDbl(e) {
    const rect = wrap.getBoundingClientRect(); const x = e.clientX - rect.left, y = e.clientY - rect.top; const h = hit(x, y);
    if (h.area === 'colhdr' && h.edge != null) { GS.ops.autofitCols(colsForResize(h.edge)); return; }
    if (h.area === 'rowhdr' && h.edge != null) { GS.ops.autofitRows(rowsForResize(h.edge)); return; }
    if (h.area === 'cell') {
      const s = sh(); const cur = expandMerges(s, GS.norm(s.sel));
      const fx = G.colX(cur.c2) + s.cols.size(cur.c2) * z(), fy = G.rowY(cur.r2) + s.rows.size(cur.r2) * z();
      if (Math.abs(x - fx) <= 5 && Math.abs(y - fy) <= 5) { GS.ops.fillDownToData(); return; }
      const cell = GS.getCell(s, h.r, h.c); if (cell?.dv?.type === 'checkbox' || cell?.dv?.type === 'list') return;
      G.startEdit();
    }
  }

  // ------------------------------------------------------------------ dropdown (data validation list)
  G.dropdown = (r, c) => {
    const s = sh(); const cell = GS.getCell(s, r, c); const dv = cell?.dv; if (!dv) return;
    const values = GS.ops.listValues(s, dv); const rc = G.cellRect(r, c); const wr = wrap.getBoundingClientRect();
    const anchor = GS.at(wr.left + rc.x, wr.top + rc.y + rc.h);
    const cur = cell.v == null ? '' : String(cell.v);
    const p = GS.popup(anchor, `<div class="dd-pop" style="min-width:${Math.max(200, rc.w)}px"><div class="dd-search">${GS.ic('search')}<input placeholder=""></div><div class="dd-list">${values.map((v, i) => { const col = G.chipColor(cell, v); return `<div class="dd-item" data-i="${i}"><span class="chip" style="background:${col.bg};color:${col.fg}">${GS.esc(v)}</span>${String(v) === cur ? GS.ic('check') : ''}</div>`; }).join('')}</div>${dv.allowEdit !== false ? `<div class="dd-foot"><button class="ibtn" title="Edit dropdown">${GS.ic('edit')}</button></div>` : ''}</div>`);
    const inp = p.querySelector('input'); setTimeout(() => inp.focus(), 20);
    inp.oninput = () => { const q = inp.value.toLowerCase(); p.querySelectorAll('.dd-item').forEach((it) => { it.style.display = it.textContent.toLowerCase().includes(q) ? '' : 'none'; }); };
    inp.onkeydown = (e) => { if (e.key === 'Escape') { GS.closePopups(); G.focus(); } if (e.key === 'Enter') { const first = [...p.querySelectorAll('.dd-item')].find((x) => x.style.display !== 'none'); first?.click(); } };
    p.querySelectorAll('.dd-item').forEach((it) => { it.onclick = () => { GS.closePopups(); const v = values[+it.dataset.i]; GS.ops.enterValue(s, r, c, String(v)); G.focus(); }; });
    p.querySelector('.dd-foot .ibtn')?.addEventListener('click', () => { GS.closePopups(); GS.dialogs.dataValidation(); });
  };

  // ------------------------------------------------------------------ keyboard
  function onKey(e) {
    if (document.activeElement !== scroller && document.activeElement !== editor) return;
    const s = sh(); const k = e.key; const ctrl = e.ctrlKey || e.metaKey;
    if (G.editing) {
      if (GS.autocompleteKey?.(e)) return;
      if (k === 'Enter' && e.altKey) { e.preventDefault(); const p = editor.selectionStart; editor.setRangeText('\n', p, editor.selectionEnd, 'end'); positionEditor(); GS.onEditChange?.(editor.value); return; }
      if (k === 'Enter') { e.preventDefault(); if (ctrl) { GS.ops.fillSelectionWith(editor.value); G.editing = null; editor.classList.add('hidden'); G.focus(); return; } G.commit(e.shiftKey ? -1 : 1, 0); return; }
      if (k === 'Tab') { e.preventDefault(); G.commit(0, e.shiftKey ? -1 : 1); return; }
      if (k === 'Escape') { e.preventDefault(); G.cancel(); return; }
      if (k === 'F4' && G.isFormulaEditing()) { e.preventDefault(); GS.ops.cycleAbsolute(editor); positionEditor(); updateRefHighlights(); G.render(); return; }
      if (k === 'F2') { e.preventDefault(); G.editing.mode = G.editing.mode === 'edit' ? 'enter' : 'edit'; GS.onSelection?.(); return; }
      if (G.editing.mode === 'enter' && /^Arrow/.test(k)) {
        e.preventDefault();
        if (G.isFormulaEditing() && (canInsertRef() || refAnchor)) { // point mode: arrows pick references
          const base = refAnchor || { r: G.editing.r, c: G.editing.c };
          const nr = k === 'ArrowDown' ? base.r + 1 : k === 'ArrowUp' ? base.r - 1 : base.r; const nc = k === 'ArrowRight' ? base.c + 1 : k === 'ArrowLeft' ? base.c - 1 : base.c;
          refAnchor = { r: Math.max(0, nr), c: Math.max(0, nc) }; insertRef({ r1: refAnchor.r, c1: refAnchor.c, r2: refAnchor.r, c2: refAnchor.c }, s.name); return;
        }
        G.commit(k === 'ArrowDown' ? 1 : k === 'ArrowUp' ? -1 : 0, k === 'ArrowRight' ? 1 : k === 'ArrowLeft' ? -1 : 0); return;
      }
      refAnchor = null;
      return;
    }
    if (document.activeElement !== scroller) return;
    if (ctrl && !e.altKey) {
      const lower = k.toLowerCase();
      const map = { b: () => GS.ops.toggleFont('bold'), i: () => GS.ops.toggleFont('italic'), u: () => GS.ops.toggleFont('underline'), 5: () => GS.ops.toggleFont('strike'), z: GS.undo, y: GS.redo, a: () => GS.ops.selectAll(), d: () => GS.ops.fillDir('down'), r: () => GS.ops.fillDir('right'), f: () => GS.dialogs.find(), h: () => GS.dialogs.find(true), g: () => GS.dialogs.goTo(), k: () => GS.dialogs.link(), 1: () => GS.dialogs.formatCells(), ';': () => GS.ops.insertNow(e.shiftKey ? 'time' : 'date'), s: () => GS.cmd.save(), o: () => GS.cmd.open(), n: () => GS.cmd.newBook(), p: () => GS.cmd.print(), l: () => e.shiftKey && GS.ops.toggleFilter(), '`': () => GS.ops.toggleFormulas(), ' ': () => G.select(0, s.sel.c1, GS.MAX_ROWS - 1, s.sel.c2, { ar: s.sel.ar, ac: s.sel.ac, noScroll: true }), '-': () => GS.ops.deleteCellsDialog(), '+': () => GS.ops.insertCellsDialog(), '=': () => e.shiftKey && GS.ops.insertCellsDialog() };
      if (/^Arrow/.test(k)) { e.preventDefault(); move(k === 'ArrowDown' ? 1 : k === 'ArrowUp' ? -1 : 0, k === 'ArrowRight' ? 1 : k === 'ArrowLeft' ? -1 : 0, e.shiftKey, true); return; }
      if (k === 'Home') { e.preventDefault(); G.select(s.frozen.rows || 0, s.frozen.cols || 0); return; }
      if (k === 'End') { e.preventDefault(); const u = GS.used(s); G.select(Math.max(0, u.r2), Math.max(0, u.c2)); return; }
      if (k === 'PageDown' || k === 'PageUp') { e.preventDefault(); GS.ops.switchSheet(GS.wb.active + (k === 'PageDown' ? 1 : -1)); return; }
      const fn = map[lower] || map[k];
      if (fn) { e.preventDefault(); fn(); }
      return;
    }
    if (e.shiftKey && k === ' ') { e.preventDefault(); G.select(s.sel.r1, 0, s.sel.r2, GS.MAX_COLS - 1, { ar: s.sel.ar, ac: s.sel.ac, noScroll: true }); return; }
    if (e.altKey && (k === '=' )) { e.preventDefault(); GS.ops.autoSum('SUM'); return; }
    if (e.altKey && k === 'ArrowDown') { const c = GS.getCell(s, s.sel.ar, s.sel.ac); if (c?.dv?.type === 'list') { e.preventDefault(); G.dropdown(s.sel.ar, s.sel.ac); } return; }
    switch (k) {
      case 'ArrowDown': case 'ArrowUp': case 'ArrowLeft': case 'ArrowRight': e.preventDefault(); move(k === 'ArrowDown' ? 1 : k === 'ArrowUp' ? -1 : 0, k === 'ArrowRight' ? 1 : k === 'ArrowLeft' ? -1 : 0, e.shiftKey); return;
      case 'Enter': e.preventDefault(); moveInSel(e.shiftKey ? -1 : 1, 0); return;
      case 'Tab': e.preventDefault(); moveInSel(0, e.shiftKey ? -1 : 1); return;
      case 'Home': e.preventDefault(); G.select(s.sel.ar, 0); return;
      case 'PageDown': case 'PageUp': { e.preventDefault(); const rows = Math.max(1, Math.floor((scroller.clientHeight - hdrH()) / (20 * z())) - 1); move(k === 'PageDown' ? rows : -rows, 0, e.shiftKey); return; }
      case 'F2': e.preventDefault(); G.startEdit(); return;
      case 'Delete': e.preventDefault(); GS.ops.clear('contents'); return;
      case 'Backspace': e.preventDefault(); G.startEdit(''); return;
      case 'Escape': if (G.clipSrc) { G.clipSrc = null; G.render(); } return;
      case 'F4': e.preventDefault(); GS.ops.repeatLast?.(); return;
      case 'F9': e.preventDefault(); GS.calc.recalcAll(); G.render(); return;
      case 'ContextMenu': e.preventDefault(); { const rc = G.cellRect(s.sel.ar, s.sel.ac); const wr = wrap.getBoundingClientRect(); GS.ops.contextMenu({ clientX: wr.left + rc.x + rc.w / 2, clientY: wr.top + rc.y + rc.h / 2 }); } return;
      default:
        if (k.length === 1 && !e.altKey) { e.preventDefault(); G.startEdit(k); }
    }
  }

  // ------------------------------------------------------------------ init
  G.init = () => {
    wrap = $('#gridWrap'); scroller = $('#gridScroll'); spacer = $('#gridSpacer'); canvas = $('#gridCanvas'); editor = $('#cellEditor');
    ctx = canvas.getContext('2d', { alpha: false });
    scroller.addEventListener('scroll', () => { const s = sh(); s.scroll = { x: scroller.scrollLeft / z(), y: scroller.scrollTop / z() }; if (G.editing) positionEditor(); draw(); });
    scroller.addEventListener('mousedown', onDown);
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
    scroller.addEventListener('dblclick', onDbl);
    scroller.addEventListener('contextmenu', (e) => { e.preventDefault(); if (G.editing) return; GS.ops.contextMenu(e); });
    scroller.addEventListener('wheel', (e) => { if (e.ctrlKey) { e.preventDefault(); GS.ops.setZoom(Math.round(((sh().zoom || 100) + (e.deltaY < 0 ? 10 : -10)) / 10) * 10); } }, { passive: false });
    scroller.addEventListener('mouseleave', () => GS.hideNoteTip?.());
    document.addEventListener('keydown', onKey);
    editor.addEventListener('input', () => { refAnchor = null; positionEditor(); GS.onEditChange?.(editor.value); updateRefHighlights(); G.render(); GS.autocomplete?.(editor); });
    editor.addEventListener('blur', () => { setTimeout(() => { if (G.editing && document.activeElement !== editor && !document.activeElement?.closest?.('#fxBar, .popup, .modal')) G.commit(); }, 0); });
    new ResizeObserver(() => { draw(); }).observe(wrap);
    setInterval(() => { if (G.clipSrc) draw(); }, 120);
    G.focus();
  };
  G.hit = hit;
  G.wrapRect = () => wrap.getBoundingClientRect();
  G.scroller = () => scroller;
})(window.GS);
