'use strict';
/* geeSheets — start screen templates (built as real workbooks with live formulas) */
(function (GS) {
  const T = [];
  const put = (s, a, val, st) => { const p = GS.parseAddr(a); const cell = {}; if (typeof val === 'string' && val.startsWith('=')) { cell.f = val.slice(1); cell.v = null; } else if (val !== undefined && val !== null) cell.v = val; if (st) cell.s = st; s.cells.set(GS.key(p.r, p.c), { ...(s.cells.get(GS.key(p.r, p.c)) || {}), ...cell }); };
  const style = (s, rng, st) => { const g = GS.parseRange(rng); for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { const k = GS.key(r, c); const cell = s.cells.get(k) || {}; cell.s = GS.mergeStyle(cell.s, st); s.cells.set(k, cell); } };
  const widths = (s, list) => list.forEach((w, i) => { if (w) s.cols.set(i, w); });
  const merge = (s, rng) => s.merges.push(GS.parseRange(rng));
  const money = '"₺"#,##0.00';
  const BLUE = '#4472C4', LIGHT = '#D9E1F2', MID = '#B4C6E7', DARK = '#305496';
  const hdr = { font: { bold: true, color: '#FFFFFF' }, fill: BLUE, align: { h: 'center', v: 'center', wrap: true } };
  const title = (size) => ({ font: { size, bold: false, color: DARK, name: 'Aptos Display' } });
  const bottom = (color = BLUE) => ({ border: { b: { style: 'medium', color } } });

  T.push({ id: 'blank', name: 'Blank workbook', build: () => GS.newWorkbook() });

  T.push({ id: 'welcome', name: 'Welcome to geeSheets', build: () => {
    const wb = GS.newWorkbook(); const s = wb.sheets[0]; s.name = 'Start here'; s.gridlines = false; widths(s, [24, 220, 120, 120, 120, 300]);
    put(s, 'B2', 'Welcome to geeSheets', title(26)); s.rows.set(1, 48);
    put(s, 'B3', 'A few things to try. Each takes a few seconds.', { font: { color: '#595959', size: 12 } });
    const tips = [['Type and press Enter', 'Click C7 and type 120, then press Enter.'], ['AutoSum', 'Select C11 and press Alt+= (or Home > AutoSum).'], ['Fill handle', 'Select B15, drag the small green square at its corner down to B20.'], ['Filter', 'Select a cell in the table below and press Ctrl+Shift+L.'], ['Format as currency', 'Select C7:C10 and pick Currency from the Number box.'], ['Google Sheets', 'File > Account > Sign in with Google to open your Google Sheets here.']];
    put(s, 'B5', 'What to try', { font: { bold: true, size: 14, color: DARK } }); put(s, 'F5', 'How', { font: { bold: true, size: 14, color: DARK } });
    tips.forEach(([a, b], i) => { put(s, `B${22 + i}`, a, { font: { bold: true } }); put(s, `C${22 + i}`, b); });
    put(s, 'B6', 'Item', hdr); put(s, 'C6', 'Amount', hdr);
    [['Coffee', 45], ['Lunch', 180], ['Bus card', 60], ['Books', 240]].forEach(([n, v], i) => { put(s, `B${7 + i}`, n); put(s, `C${7 + i}`, v); });
    put(s, 'B11', 'Total', { font: { bold: true } }); style(s, 'B11:C11', { border: { t: { style: 'thin', color: '#000000' } } });
    put(s, 'B15', 'Monday'); put(s, 'D15', 'Item 1'); put(s, 'E15', 1); put(s, 'E16', 2);
    put(s, 'B21', 'Shortcuts', { font: { bold: true, size: 14, color: DARK } });
    s.merges.push(...[22, 23, 24, 25, 26, 27].map((r) => ({ r1: r - 1, c1: 2, r2: r - 1, c2: 5 })));
    return wb;
  } });

  T.push({ id: 'formulas', name: 'Get started with Formulas', build: () => {
    const wb = GS.newWorkbook(); const s = wb.sheets[0]; s.name = 'Formulas'; widths(s, [20, 140, 90, 90, 90, 40, 360]);
    put(s, 'B2', 'Get started with formulas', title(22)); s.rows.set(1, 40);
    put(s, 'B4', 'Fruit', hdr); put(s, 'C4', 'Qty', hdr); put(s, 'D4', 'Price', hdr); put(s, 'E4', 'Total', hdr);
    [['Apples', 12, 4.5], ['Oranges', 7, 6], ['Bananas', 20, 3.25], ['Pears', 5, 7.75], ['Grapes', 9, 11]].forEach(([n, q, p], i) => { const r = 5 + i; put(s, `B${r}`, n); put(s, `C${r}`, q); put(s, `D${r}`, p, { numFmt: money }); put(s, `E${r}`, `=C${r}*D${r}`, { numFmt: money }); });
    const ex = [['=SUM(E5:E9)', 'SUM adds up a range.'], ['=AVERAGE(D5:D9)', 'AVERAGE finds the mean.'], ['=MAX(C5:C9)', 'MAX returns the largest value.'], ['=COUNTIF(C5:C9,">8")', 'COUNTIF counts cells that meet a condition.'], ['=IF(E5>50,"Big order","Small order")', 'IF picks between two results.'], ['=VLOOKUP("Pears",B5:E9,4,FALSE)', 'VLOOKUP finds a row and returns a column from it.'], ['=TEXT(TODAY(),"dddd, d mmmm yyyy")', 'TODAY and TEXT show the date nicely.']];
    put(s, 'B12', 'Formula', hdr); put(s, 'E12', 'Result', hdr); put(s, 'G12', 'What it does', hdr);
    ex.forEach(([f, d], i) => { const r = 13 + i; put(s, `B${r}`, `'${f}`, { font: { name: 'Consolas', color: '#C00000' } }); put(s, `E${r}`, f, { numFmt: i < 2 ? money : undefined, font: { bold: true } }); put(s, `G${r}`, d); });
    s.merges.push(...[13, 14, 15, 16, 17, 18, 19].map((r) => ({ r1: r - 1, c1: 1, r2: r - 1, c2: 3 })), { r1: 11, c1: 1, r2: 11, c2: 3 });
    return wb;
  } });

  T.push({ id: 'budget', name: 'Personal monthly budget', build: () => {
    const wb = GS.newWorkbook(); const s = wb.sheets[0]; s.name = 'Monthly Budget'; s.gridlines = false;
    widths(s, [14, 190, 120, 120, 120, 40, 190, 120, 120, 120]);
    put(s, 'B2', 'Personal Monthly Budget', { font: { size: 30, color: BLUE, name: 'Aptos Display' }, align: { v: 'center' } }); s.rows.set(1, 70); style(s, 'B2:J2', { border: { b: { style: 'medium', color: '#70AD47' } } });
    const block = (r, label) => { put(s, `B${r}`, label, { font: { size: 15, color: DARK } }); style(s, `B${r}:C${r}`, bottom()); };
    block(4, 'Projected Monthly Income'); put(s, 'B5', 'Income 1'); put(s, 'C5', 4300, { numFmt: money }); put(s, 'B6', 'Extra income'); put(s, 'C6', 300, { numFmt: money }); put(s, 'B7', 'Total monthly income', { font: { bold: true }, fill: '#F2F2F2' }); put(s, 'C7', '=SUM(C5:C6)', { numFmt: money, font: { bold: true }, fill: '#F2F2F2' });
    block(9, 'Actual Monthly Income'); put(s, 'B10', 'Income 1'); put(s, 'C10', 4000, { numFmt: money }); put(s, 'B11', 'Extra income'); put(s, 'C11', 300, { numFmt: money }); put(s, 'B12', 'Total monthly income', { font: { bold: true }, fill: '#F2F2F2' }); put(s, 'C12', '=SUM(C10:C11)', { numFmt: money, font: { bold: true }, fill: '#F2F2F2' });
    const box = [['E4', 'Projected Balance\n(income minus expenses)', '=C7-D30-I30', '#8EA9DB'], ['E6', 'Actual Balance\n(income minus expenses)', '=C12-E30-J30', '#B4C6E7'], ['E8', 'Difference\n(Actual minus projected)', '=G6-G4', '#D9E1F2']];
    box.forEach(([a, l, f, bg]) => { const p = GS.parseAddr(a); put(s, a, l, { fill: bg, font: { bold: true }, align: { wrap: true, v: 'center' } }); merge(s, `${a}:${GS.colName(p.c + 1)}${p.r + 2}`); put(s, `G${p.r + 1}`, f, { fill: bg, numFmt: `${money};[Red]-${money}`, align: { h: 'right', v: 'center' }, font: { bold: true } }); merge(s, `G${p.r + 1}:J${p.r + 2}`); });
    const table = (col, r0, name, items) => {
      const c = GS.colIndex(col); const C = (i) => GS.colName(c + i);
      put(s, `${C(0)}${r0}`, name, { font: { size: 15, color: DARK } }); style(s, `${C(0)}${r0}:${C(3)}${r0}`, bottom());
      put(s, `${C(1)}${r0 + 1}`, 'Projected Cost', { font: { bold: true }, align: { h: 'center', wrap: true } }); put(s, `${C(2)}${r0 + 1}`, 'Actual Cost', { font: { bold: true }, align: { h: 'center', wrap: true } }); put(s, `${C(3)}${r0 + 1}`, 'Difference', { font: { bold: true }, align: { h: 'center' } });
      items.forEach(([n, p, a], i) => { const r = r0 + 2 + i; put(s, `${C(0)}${r}`, n); if (p != null) put(s, `${C(1)}${r}`, p, { numFmt: money }); if (a != null) put(s, `${C(2)}${r}`, a, { numFmt: money }); put(s, `${C(3)}${r}`, `=${C(1)}${r}-${C(2)}${r}`, { numFmt: `${money};[Red]-${money}` }); style(s, `${C(0)}${r}:${C(3)}${r}`, { border: { b: { style: 'thin', color: '#D9D9D9' } } }); });
      const tr = r0 + 2 + items.length; put(s, `${C(0)}${tr}`, 'Subtotal', { font: { bold: true }, fill: '#F2F2F2' }); [1, 2, 3].forEach((i) => put(s, `${C(i)}${tr}`, `=SUM(${C(i)}${r0 + 2}:${C(i)}${tr - 1})`, { numFmt: money, font: { bold: true }, fill: '#F2F2F2' }));
      return tr;
    };
    const t1 = table('B', 14, 'Housing', [['Mortgage or rent', 1000, 1000], ['Phone', 54, 100], ['Electricity', 44, 56], ['Gas', 22, 28], ['Water and sewer', 8, 8], ['Cable', 34, 34], ['Waste removal', 10, 10], ['Maintenance or repairs', 23, 0], ['Supplies', 0, 0], ['Other', 0, 0]]);
    const t2 = table('G', 14, 'Entertainment', [['Video/DVD', null, null], ['CDs', null, null], ['Movies', null, null], ['Concerts', null, null], ['Sporting events', null, null], ['Live theater', null, null], ['Other', null, null]]);
    // totals used by the balance boxes (row 30)
    put(s, 'B30', 'Total expenses', { font: { bold: true, color: DARK } }); put(s, 'D30', `=C${t1}`, { numFmt: money }); put(s, 'E30', `=D${t1}`, { numFmt: money }); put(s, 'I30', `=H${t2}`, { numFmt: money }); put(s, 'J30', `=I${t2}`, { numFmt: money });
    s.rows.set(14, 34);
    return wb;
  } });

  const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const calendar = (name, startMonth, label) => {
    const wb = GS.newWorkbook(); const s = wb.sheets[0]; s.name = name; s.gridlines = false;
    s.cols.def = 30; widths(s, [14]);
    const yr = new Date().getFullYear();
    put(s, 'B2', label, title(24)); s.rows.set(1, 44); put(s, 'H2', yr, { font: { size: 24, bold: true, color: BLUE }, align: { h: 'left' } }); merge(s, 'H2:J2');
    for (let m = 0; m < 12; m++) {
      const bm = (startMonth - 1 + m) % 12 + 1; const yOff = startMonth - 1 + m >= 12 ? '+1' : '';
      const br = 4 + Math.floor(m / 3) * 9, bc = 1 + (m % 3) * 8;
      const C = (i) => GS.colName(bc + i);
      put(s, `${C(0)}${br}`, `=UPPER(TEXT(DATE($H$2${yOff},${bm},1),"mmmm"))`, { font: { bold: true, color: DARK } }); merge(s, `${C(0)}${br}:${C(6)}${br}`);
      ['M', 'T', 'W', 'T', 'F', 'S', 'S'].forEach((d, i) => put(s, `${C(i)}${br + 1}`, d, { font: { bold: true, color: '#FFFFFF', size: 9 }, fill: i > 4 ? '#8EA9DB' : BLUE, align: { h: 'center' } }));
      for (let w = 0; w < 6; w++) for (let d = 0; d < 7; d++) {
        const k = w * 7 + d; const base = `DATE($H$2${yOff},${bm},1)-WEEKDAY(DATE($H$2${yOff},${bm},1),2)+${k + 1}`;
        put(s, `${C(d)}${br + 2 + w}`, `=IF(MONTH(${base})=${bm},DAY(${base}),"")`, { align: { h: 'center' }, font: { size: 10, color: d > 4 ? '#7F7F7F' : '#000000' } });
      }
    }
    for (let i = 0; i < 26; i++) if (i % 8 === 7) s.cols.set(i + 1, 14);
    return wb;
  };
  T.push({ id: 'calendar', name: 'Any year calendar', build: () => calendar('Calendar', 1, 'Calendar') });
  T.push({ id: 'academic', name: 'Academic calendar', build: () => calendar('Academic Year', 9, 'Academic Calendar') });

  T.push({ id: 'loan', name: 'Loan amortization schedule', build: () => {
    const wb = GS.newWorkbook(); const s = wb.sheets[0]; s.name = 'Loan Amortization'; widths(s, [14, 70, 110, 130, 120, 120, 120, 130]);
    put(s, 'B2', 'Loan Amortization Schedule', { font: { size: 22, color: '#2E7D32', name: 'Aptos Display' } }); s.rows.set(1, 42);
    const inp = [['Loan amount', 200000, money], ['Annual interest rate', 0.045, '0.00%'], ['Loan period in years', 15, '0'], ['Payments per year', 12, '0'], ['Start date of loan', Math.floor(GS.ymdToSerial(new Date().getFullYear(), 1, 1)), GS.locale.dateFmt]];
    put(s, 'B4', 'Enter values', { font: { bold: true, color: '#2E7D32' } }); style(s, 'B4:D4', bottom('#2E7D32'));
    inp.forEach(([l, v, f], i) => { put(s, `B${5 + i}`, l); merge(s, `B${5 + i}:C${5 + i}`); put(s, `D${5 + i}`, v, { numFmt: f, fill: '#E2EFDA' }); });
    put(s, 'F4', 'Loan summary', { font: { bold: true, color: '#2E7D32' } }); style(s, 'F4:H4', bottom('#2E7D32'));
    const sum = [['Scheduled payment', '=-PMT(D6/D8,D7*D8,D5)', money], ['Scheduled number of payments', '=D7*D8', '0'], ['Total interest', '=G5*G6-D5', money], ['Total cost of loan', '=G5*G6', money]];
    sum.forEach(([l, f, fm], i) => { put(s, `F${5 + i}`, l); put(s, `G${5 + i}`, f, { numFmt: fm, font: { bold: true } }); });
    s.cols.set(5, 200);
    const H = ['Pmt No.', 'Payment Date', 'Beginning Balance', 'Payment', 'Principal', 'Interest', 'Ending Balance'];
    H.forEach((h, i) => put(s, `${GS.colName(1 + i)}12`, h, { ...hdr, fill: '#2E7D32' })); s.rows.set(11, 32);
    for (let i = 1; i <= 180; i++) {
      const r = 12 + i;
      put(s, `B${r}`, `=IF(${i}<=$G$6,${i},"")`, { align: { h: 'center' } });
      put(s, `C${r}`, `=IF(B${r}="","",EDATE($D$9,B${r}-1))`, { numFmt: GS.locale.dateFmt });
      put(s, `D${r}`, i === 1 ? `=IF(B${r}="","",$D$5)` : `=IF(B${r}="","",H${r - 1})`, { numFmt: money });
      put(s, `E${r}`, `=IF(B${r}="","",$G$5)`, { numFmt: money });
      put(s, `F${r}`, `=IF(B${r}="","",E${r}-G${r})`, { numFmt: money });
      put(s, `G${r}`, `=IF(B${r}="","",D${r}*$D$6/$D$8)`, { numFmt: money });
      put(s, `H${r}`, `=IF(B${r}="","",D${r}-F${r})`, { numFmt: money });
      if (i % 2 === 0) style(s, `B${r}:H${r}`, { fill: '#F2F8EE' });
    }
    s.frozen = { rows: 12, cols: 0 };
    return wb;
  } });

  GS.TEMPLATES = T;

  // ------------------------------------------------------------------ thumbnail renderer (small canvas)
  GS.templatePreview = (tpl) => {
    const cv = document.createElement('canvas'); const W = 312, Hh = 208; cv.width = W; cv.height = Hh; const g = cv.getContext('2d');
    g.fillStyle = '#fff'; g.fillRect(0, 0, W, Hh);
    if (tpl.id === 'blank') {
      const cw = 52, rh = 20; g.fillStyle = '#f3f3f3'; g.fillRect(0, 0, W, 20); g.fillRect(0, 0, 24, Hh); g.strokeStyle = '#e0e0e0';
      for (let x = 24; x < W; x += cw) { g.beginPath(); g.moveTo(x + 0.5, 0); g.lineTo(x + 0.5, Hh); g.stroke(); }
      for (let y = 20; y < Hh; y += rh) { g.beginPath(); g.moveTo(0, y + 0.5); g.lineTo(W, y + 0.5); g.stroke(); }
      g.fillStyle = '#666'; g.font = '11px Segoe UI'; ['A', 'B', 'C', 'D', 'E'].forEach((l, i) => g.fillText(l, 24 + i * cw + cw / 2 - 3, 14)); for (let i = 1; i <= 9; i++) g.fillText(String(i), 8, 20 + i * rh - 6);
      g.strokeStyle = '#107c41'; g.lineWidth = 2; g.strokeRect(25, 21, cw - 2, rh - 2);
      return cv;
    }
    const prev = GS.wb; let wb;
    try { wb = tpl.build(); GS.wb = wb; GS.calc.rebuild(); } catch { GS.wb = prev; return cv; }
    const s = wb.sheets[0]; const k = 0.42; g.scale(k, k);
    let y = 0;
    for (let r = 0; r < 40 && y < Hh / k; r++) {
      const h = s.rows.size(r); let x = 0;
      for (let c = 0; c < 16 && x < W / k; c++) {
        const w = s.cols.size(c); const cell = GS.getCell(s, r, c);
        const m = GS.mergeAt(s, r, c);
        if (m && (m.r1 !== r || m.c1 !== c)) { x += w; continue; }
        let mw = w, mh = h; if (m) { mw = 0; for (let cc = m.c1; cc <= m.c2; cc++) mw += s.cols.size(cc); mh = 0; for (let rr = m.r1; rr <= m.r2; rr++) mh += s.rows.size(rr); }
        if (cell?.s?.fill) { g.fillStyle = cell.s.fill; g.fillRect(x, y, mw, mh); }
        if (s.gridlines) { g.strokeStyle = '#e8e8e8'; g.strokeRect(x + 0.5, y + 0.5, w, h); }
        if (cell?.s?.border?.b) { g.fillStyle = cell.s.border.b.color || '#000'; g.fillRect(x, y + mh - 2, mw, 2); }
        const t = cell ? GS.formatValue(cell.v, cell.s?.numFmt) : '';
        if (t) { g.save(); g.beginPath(); g.rect(x, y, Math.max(mw, 400), mh); g.clip(); g.font = GS.grid.fontOf(cell.s, 1); g.fillStyle = cell.s?.font?.color || '#000'; const right = typeof cell.v === 'number' && !cell.s?.align?.h; const tw = g.measureText(t.split('\n')[0]).width; g.fillText(t.split('\n')[0], right ? x + mw - tw - 3 : cell.s?.align?.h === 'center' ? x + (mw - tw) / 2 : x + 3, y + mh - 5); g.restore(); }
        x += w;
      }
      y += h;
    }
    GS.wb = prev;
    GS.calc.rebuild({ keepRemote: true, noRecalc: true }); // restore the open workbook's dependency graph
    return cv;
  };
  // previews are cached: building templates costs a little
  const cache = new Map();
  GS.templateThumb = (tpl) => { if (!cache.has(tpl.id)) cache.set(tpl.id, GS.templatePreview(tpl).toDataURL()); return cache.get(tpl.id); };
})(window.GS);
