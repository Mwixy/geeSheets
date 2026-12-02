'use strict';
/* geeSheets — app shell: files, formula bar, sheet tabs, status bar, commands */
(function (GS) {
  const { $, $$, esc, ic } = GS;
  const C = GS.cmd = {};
  GS.file = { name: 'Book1', path: null, size: 0 };
  GS.source = null; // null (new/local) | {type:'local'} | {type:'google', id, canEdit} | {type:'drivefile', id}
  GS.autosave = false;
  let bookN = 1;

  // ------------------------------------------------------------------ load / title / read-only
  GS.loadWorkbook = (wb, meta = {}, opts = {}) => {
    if (GS.grid.editing) GS.grid.cancel();
    GS.google.stopPolling?.();
    GS.wb = wb; GS.file = { name: meta.name || 'Book1', path: meta.path || null, size: meta.size || 0 }; GS.source = meta.source || (meta.path ? { type: 'local' } : null);
    GS.objects.selected = null; GS.grid.extra = []; GS.clip = null; GS.grid.clipSrc = null;
    GS.setReadOnly(false);
    GS.calc.rebuild({ keepRemote: !!opts.keepRemote });
    GS.clearHistory(); GS.setDirty(false);
    GS.hideBackstage(); GS.renderTabs(); GS.grid.syncScroll(); GS.grid.renderNow(); GS.objects.render(); GS.onSelection(); GS.ribbon.render(); GS.updateTitle(); GS.setAutosaveUI();
    GS.setSyncStatus(GS.source?.type === 'google' || GS.source?.type === 'drivefile' ? 'saved' : 'none');
  };
  GS.updateTitle = () => {
    const name = GS.file.name || 'Book1';
    $('#docTitle').textContent = `${name}${GS.source?.type === 'google' ? '' : GS.dirty && GS.file.path ? ' •' : ''} - geeSheets`;
    document.title = `${name} - geeSheets`;
    $('#qUndo')?.toggleAttribute('disabled', !GS.history.undo.length); $('#qRedo')?.toggleAttribute('disabled', !GS.history.redo.length);
  };
  GS.setReadOnly = (on, reason = '') => {
    GS.readOnly = !!on; GS.readOnlyReason = reason;
    $('#roBar').classList.toggle('hidden', !on); $('#roText').textContent = reason || 'Read-only';
    GS.ribbon?.update(); GS.grid?.render?.();
  };
  GS.setSyncStatus = (st, msg) => {
    const el = $('#syncState'); if (!el) return;
    const map = { none: ['', ''], pending: ['cloud_upload', 'Saving…'], saving: ['sync', 'Saving…'], saved: ['cloud_done', GS.source?.type === 'google' ? 'Saved to Google Sheets' : 'Saved to Google Drive'], error: ['cloud_off', 'Not saved'], local: ['check', 'Saved'] };
    const [icon, label] = map[st] || map.none;
    el.className = `sync ${st}`; el.innerHTML = icon ? `${ic(icon)}<span>${label}</span>` : ''; el.title = msg || label;
  };
  GS.setAutosaveUI = () => {
    const t = $('#autosave'); const cloud = GS.source?.type === 'google' || GS.source?.type === 'drivefile';
    const on = cloud || (GS.autosave && !!GS.file.path && /\.xlsx$/i.test(GS.file.path));
    t.classList.toggle('on', on); t.querySelector('.tl').textContent = on ? 'On' : 'Off';
    $('#autosaveWrap').classList.toggle('locked', cloud);
    $('#autosaveWrap').title = cloud ? 'Changes are saved to Google automatically' : 'AutoSave saves your workbook automatically while you work';
  };
  GS.setAutosave = (on) => { GS.autosave = on; localStorage.setItem('gs-autosave', on ? '1' : '0'); GS.setAutosaveUI(); if (on && !GS.file.path && !GS.source) C.save(); };
  let autoT;
  GS.listeners.add((op) => { if (op.t !== 'tx' && op.t !== 'undo' && op.t !== 'redo') return; GS.updateTitle(); if (GS.autosave && GS.file.path && /\.xlsx$/i.test(GS.file.path) && GS.source?.type === 'local') { clearTimeout(autoT); autoT = setTimeout(() => C.save(), 2500); } });

  GS.afterChange = (t, isUndo) => {
    if (isUndo) {
      const cells = []; let structural = false;
      for (const p of t.patches) { if (p.t === 'cell') { const sh = GS.wb.sheets.find((x) => x.id === p.sid); if (sh) { const [r, c] = p.k.split(':').map(Number); cells.push({ sh, r, c }); } } else structural = true; }
      if (structural) { GS.calc.rebuild({ keepRemote: true }); GS.calc.recalcAll(); } else GS.calc.changed(cells);
      GS.renderTabs(); GS.objects.render();
    }
    GS.grid.render(); GS.onSelection(); GS.updateTitle();
  };

  // ------------------------------------------------------------------ open / new / save
  C.newBook = async (tplId = 'blank') => {
    if (GS.dirty && !(await GS.saveGuard())) return;
    const t = GS.TEMPLATES.find((x) => x.id === tplId) || GS.TEMPLATES[0];
    const wb = t.build(); bookN += GS.wb ? 1 : 0;
    GS.loadWorkbook(wb, { name: tplId === 'blank' ? `Book${bookN}` : t.name });
  };
  C.open = async () => { if (GS.dirty && !(await GS.saveGuard())) return; const f = await window.host?.openDialog(); if (f) await C.openBuffer(f.data, f.name, f.path); };
  C.openRecent = async (p) => { if (GS.dirty && !(await GS.saveGuard())) return; try { const f = await window.host.readFile(p); await C.openBuffer(f.data, f.name, f.path); } catch (e) { GS.toast(`Couldn't open the file: ${e.message}`); } };
  C.openBuffer = async (buf, name, path) => {
    GS.busy(`Opening ${name}…`);
    try {
      const res = await GS.io.read(buf, name);
      GS.loadWorkbook(res.wb, { name: name.replace(/\.(xlsx|xlsm|xls|csv|tsv|txt|ods)$/i, ''), path, size: buf.byteLength, source: path ? { type: 'local' } : null });
      GS.file.ext = (name.split('.').pop() || '').toLowerCase();
      if (/\.(csv|tsv|txt)$/i.test(name)) GS.toast('This file is a CSV. Save as Excel Workbook (.xlsx) to keep formatting and multiple sheets.', 5000);
      else if (res.warnings?.length) GS.toast(`Opened. Not everything came across: ${res.warnings.join(', ')}.`, 5000);
    } catch (e) { console.error(e); GS.toast(`geeSheets can't open "${name}": ${e.message}`, 6000); }
    finally { GS.busy(); }
  };
  C.save = async (as = false) => {
    if (GS.grid.editing) GS.grid.commit();
    const s = GS.source;
    if (!as && s?.type === 'google') { await GS.google.flush(); GS.toast('Saved to Google Sheets.'); return true; }
    if (!as && s?.type === 'drivefile') { GS.toast('Changes upload to Google Drive automatically.'); return true; }
    const ext = !as && GS.file.path ? (GS.file.path.split('.').pop() || 'xlsx').toLowerCase() : 'xlsx';
    return C.writeFile(ext, as || !GS.file.path, false);
  };
  C.saveAs = (ext = 'xlsx', copy = false) => C.writeFile(ext, true, copy);
  C.writeFile = async (ext, ask, copy) => {
    try {
      let data;
      if (ext === 'xlsx' || ext === 'xlsm') data = await GS.io.writeXlsx();
      else if (ext === 'csv') { if (GS.wb.sheets.length > 1) GS.toast('Only the current sheet is saved in a CSV file.'); data = GS.io.writeCsv(GS.sheet(), GS.locale.decimal === ',' ? ';' : ','); }
      else if (ext === 'tsv' || ext === 'txt') data = GS.io.writeCsv(GS.sheet(), '\t');
      else if (ext === 'html') data = new TextEncoder().encode(GS.io.writeHtml());
      else if (ext === 'ods' || ext === 'xls') data = GS.io.writeSheetJS(ext === 'xls' ? 'biff8' : 'ods');
      else data = await GS.io.writeXlsx();
      const res = await window.host.save({ path: ask ? null : GS.file.path, data, saveAs: ask, name: GS.file.name, ext: ext === 'tsv' ? 'tsv' : ext });
      if (!res) return false;
      if (!copy && ['xlsx', 'xlsm', 'csv', 'ods', 'xls'].includes(ext)) { GS.file.path = res.path; GS.file.name = res.name.replace(/\.[^.]+$/, ''); GS.file.size = data.byteLength; if (GS.source?.type !== 'google') { GS.source = { type: 'local' }; GS.google.stopPolling?.(); GS.setReadOnly(false); } GS.setDirty(false); GS.setSyncStatus('local'); setTimeout(() => GS.setSyncStatus('none'), 2500); }
      GS.updateTitle(); GS.setAutosaveUI();
      GS.toast(copy ? `Saved a copy as ${res.name}` : `Saved ${res.name}`);
      return true;
    } catch (e) { console.error(e); GS.toast(`Couldn't save: ${e.message}`, 6000); return false; }
  };
  GS.saveGuard = async () => {
    if (!GS.dirty || GS.source?.type === 'google' || GS.source?.type === 'drivefile') return true;
    const r = await GS.dialog('geeSheets', `<p>Want to save your changes to ${esc(GS.file.name)}?</p>`, [{ label: 'Save', primary: true, value: 'save' }, { label: 'Don\'t Save', value: 'no' }, { label: 'Cancel', value: null }]);
    if (r === 'save') return C.save(); return r === 'no';
  };
  C.closeWorkbook = () => { GS.google.stopPolling?.(); GS.loadWorkbook(GS.newWorkbook(), { name: `Book${++bookN}` }); GS.showBackstage('home', true); };
  C.importToSheet = async () => {
    const f = await window.host?.openDialog(); if (!f) return;
    const res = await GS.io.read(f.data, f.name);
    GS.tx('Import', () => GS.wbOp(() => { res.wb.sheets.forEach((s) => { let name = s.name; let i = 2; while (GS.sheetByName(name)) name = `${s.name} (${i++})`; s.name = name; GS.wb.sheets.push(s); }); GS.wb.active = GS.wb.sheets.length - 1; }, { t: 'import' }), { force: true });
    GS.calc.rebuild({ keepRemote: true }); GS.ops.switchSheet(GS.wb.active); GS.toast(`Imported ${f.name} as a new sheet.`);
  };

  // ------------------------------------------------------------------ print / pdf
  const PAPER = { A4: '210mm 297mm', A3: '297mm 420mm', A5: '148mm 210mm', Letter: '8.5in 11in', Legal: '8.5in 14in' };
  C.printHtml = (o = {}) => {
    const sheets = o.what === 'book' ? GS.wb.sheets.filter((x) => !x.hidden) : [GS.sheet()];
    return sheets.map((s) => {
      let g; const u = GS.used(s);
      if (o.what === 'sel') g = GS.norm(s.sel); else if (s.page.area) g = GS.parseRange(s.page.area); else g = { r1: 0, c1: 0, r2: Math.max(0, u.r2), c2: Math.max(0, u.c2) };
      g = { ...g, r2: Math.min(g.r2, Math.max(u.r2, g.r1)), c2: Math.min(g.c2, Math.max(u.c2, g.c1)) };
      const rows = [];
      for (let r = g.r1; r <= g.r2; r++) {
        if (s.rows.size(r) === 0) continue; const tds = [];
        for (let c = g.c1; c <= g.c2; c++) {
          if (s.cols.size(c) === 0) continue; const m = GS.mergeAt(s, r, c); if (m && (m.r1 !== r || m.c1 !== c)) continue;
          const cell = GS.getCell(s, r, c); const st = cell?.s || {}; const t = GS.formatValue(cell?.v, st.numFmt); const num = typeof cell?.v === 'number';
          const b = st.border || {}; const bs = (x) => (x ? `${x.style === 'thick' ? 3 : x.style === 'medium' ? 2 : 1}px ${x.style === 'double' ? 'double' : /dash/.test(x.style) ? 'dashed' : /dot/.test(x.style) ? 'dotted' : 'solid'} ${x.color || '#000'}` : '');
          const css = [`width:${s.cols.size(c)}px`, `height:${s.rows.size(r)}px`, st.fill && `background:${st.fill}`, `font-family:${GS.fontCss(st.font?.name)}`, `font-size:${st.font?.size || 11}pt`, st.font?.bold && 'font-weight:bold', st.font?.italic && 'font-style:italic', st.font?.color && `color:${st.font.color}`, (st.font?.underline || st.font?.strike) && `text-decoration:${[st.font.underline && 'underline', st.font.strike && 'line-through'].filter(Boolean).join(' ')}`, `text-align:${st.align?.h || (num ? 'right' : 'left')}`, `vertical-align:${st.align?.v === 'center' ? 'middle' : st.align?.v || 'bottom'}`, st.align?.wrap && 'white-space:pre-wrap', b.t && `border-top:${bs(b.t)}`, b.b && `border-bottom:${bs(b.b)}`, b.l && `border-left:${bs(b.l)}`, b.r && `border-right:${bs(b.r)}`].filter(Boolean).join(';');
          tds.push(`<td${m ? ` rowspan="${m.r2 - m.r1 + 1}" colspan="${m.c2 - m.c1 + 1}"` : ''} style="${css}">${esc(t)}</td>`);
        }
        rows.push(`<tr>${tds.join('')}</tr>`);
      }
      const imgs = s.objects.filter((ob) => ob.type === 'image' || ob.type === 'chart').map((ob) => `<img src="${ob.type === 'chart' ? GS.objects.chartPng(ob) : ob.src}" style="width:${ob.w}px;height:${ob.h}px;margin:8px 0;display:block">`).join('');
      return `<div class="print-sheet" style="page-break-after:always"><table class="${(o.grid ?? s.page.printGridlines) ? 'grid' : ''}" style="border-collapse:collapse">${rows.join('')}</table>${imgs}</div>`;
    }).join('');
  };
  function preparePrint(o) {
    const s = GS.sheet(); const orient = o.orient || s.page.orient; const size = o.size || s.page.size;
    const margin = { normal: '1.9cm 1.8cm', wide: '2.54cm', narrow: '1.91cm 0.64cm' }[s.page.margins] || '1.9cm 1.8cm';
    const area = $('#printArea'); area.className = (o.grid ?? s.page.printGridlines) ? 'grid' : '';
    area.innerHTML = `<style>@page { size: ${PAPER[size] || PAPER.A4}${orient === 'landscape' ? ' landscape' : ''}; margin: ${margin}; } #printArea td { padding: 1px 4px; } ${(o.fit ?? s.page.fit) ? '.print-sheet { zoom: 0.62; }' : ''}</style>${C.printHtml(o)}`;
    document.body.classList.add('printing');
  }
  const cleanupPrint = () => { document.body.classList.remove('printing'); $('#printArea').innerHTML = ''; };
  C.print = async (o = {}) => { preparePrint(o); try { await window.host.print(); } finally { cleanupPrint(); } };
  C.exportPdf = async (o = {}) => { preparePrint(o); try { const p = await window.host.exportPdf({ name: GS.file.name }); if (p) GS.toast('PDF exported.'); } finally { cleanupPrint(); } };

  // ------------------------------------------------------------------ misc commands used by the ribbon
  C.paste = async () => {
    if (GS.objects.pasteObject() && !GS.clip) return;
    let text = ''; try { text = await navigator.clipboard.readText(); } catch { /* permission */ }
    GS.ops.paste({ clipboardData: { getData: (t) => (t === 'text/plain' ? text : '') } });
  };
  C.copyAsPicture = async () => {
    const g = GS.grid.expandMerges(GS.sheet(), GS.norm(GS.sheet().sel)); const wr = GS.grid.wrapRect();
    const x = GS.grid.colX(g.c1), y = GS.grid.rowY(g.r1); const x2 = GS.grid.colX(g.c2) + GS.sheet().cols.size(g.c2) * GS.grid.zoom(), y2 = GS.grid.rowY(g.r2) + GS.sheet().rows.size(g.r2) * GS.grid.zoom();
    const b64 = await window.host.capture({ x: Math.round(wr.left + x), y: Math.round(wr.top + y), width: Math.round(x2 - x), height: Math.round(y2 - y) });
    try { const blob = await (await fetch(`data:image/png;base64,${b64}`)).blob(); await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]); GS.toast('Copied as a picture.'); } catch { GS.toast("Couldn't copy the picture."); }
  };
  C.formatAsTable = ([head, band]) => {
    const s = GS.sheet(); let g = GS.norm(s.sel); if (g.r1 === g.r2 && g.c1 === g.c2) g = GS.ops.currentRegion();
    if (g.r1 === g.r2 && GS.isEmpty(GS.getCell(s, g.r1, g.c1))) { GS.toast('Select the data you want to format as a table first.'); return; }
    GS.tx('Format as Table', () => {
      for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) {
        const cell = GS.getCell(s, r, c); const isHead = r === g.r1;
        GS.setCell(s, r, c, { s: GS.mergeStyle(cell?.s, isHead ? { fill: head, font: { bold: true, color: head === '#FFC000' || head === '#A5A5A5' ? '#000000' : '#FFFFFF' }, border: { b: { style: 'thin', color: head } } } : { fill: (r - g.r1) % 2 ? band : null, border: { b: { style: 'thin', color: band } } }) });
      }
      if (!s.filter) GS.structural(s, () => { s.filter = { ...g, crit: {}, hiddenRows: [] }; }, { t: 'filter' });
    });
    GS.grid.render();
  };
  C.insertCheckbox = () => { const s = GS.sheet(); const g = GS.norm(s.sel); const cells = []; GS.tx('Checkbox', () => { for (let r = g.r1; r <= Math.min(g.r2, g.r1 + 5000); r++) for (let c = g.c1; c <= Math.min(g.c2, g.c1 + 200); c++) { const v = GS.getCell(s, r, c)?.v; GS.setCell(s, r, c, { dv: { type: 'checkbox' }, v: v === true }); cells.push({ sh: s, r, c }); } }); GS.calc.changed(cells); GS.grid.render(); };
  C.recommendedChart = () => { const s = GS.sheet(); let g = GS.norm(s.sel); if (g.r1 === g.r2 && g.c1 === g.c2) g = GS.ops.currentRegion(); const cols = g.c2 - g.c1 + 1, rows = g.r2 - g.r1 + 1; const firstIsDate = GS.isDateFmt(GS.getCell(s, g.r1 + 1, g.c1)?.s?.numFmt); GS.objects.insertChart(firstIsDate || rows > 12 ? 'line' : cols === 2 && rows <= 8 ? 'pie' : 'column'); };
  C.insertIcon = async () => {
    const ICONS = ['check_circle', 'cancel', 'warning', 'info', 'star', 'favorite', 'thumb_up', 'flag', 'schedule', 'calendar_month', 'trending_up', 'trending_down', 'payments', 'savings', 'shopping_cart', 'local_shipping', 'person', 'group', 'mail', 'call', 'home', 'work', 'school', 'lightbulb', 'bolt', 'rocket_launch', 'public', 'flight', 'restaurant', 'emoji_events'];
    let pick = null;
    await GS.dialog('Insert Icons', `<div class="icon-grid">${ICONS.map((n) => `<button class="icb" data-n="${n}" title="${n.replace(/_/g, ' ')}">${ic(n)}</button>`).join('')}</div>`, [{ label: 'Insert', primary: true, run: () => pick || false }, { label: 'Cancel', value: null }], { width: 520, onOpen: (sc) => sc.querySelectorAll('.icb').forEach((b) => { b.onclick = () => { sc.querySelectorAll('.icb').forEach((x) => x.classList.remove('on')); b.classList.add('on'); pick = b.dataset.n; }; b.ondblclick = () => { pick = b.dataset.n; sc.querySelector('.btn.primary').click(); }; }) });
    if (!pick) return;
    await document.fonts.load("200px 'Material Symbols Outlined'", pick);
    const cv = document.createElement('canvas'); cv.width = cv.height = 192; const g = cv.getContext('2d'); g.font = "180px 'Material Symbols Outlined'"; g.textAlign = 'center'; g.textBaseline = 'middle'; g.fillStyle = '#107C41'; g.fillText(pick, 96, 102);
    GS.objects.add({ id: GS.uid('ic'), type: 'image', anchor: { r: GS.sheet().sel.ar, c: GS.sheet().sel.ac, dx: 4, dy: 2 }, w: 64, h: 64, src: cv.toDataURL('image/png') });
  };
  C.symbol = async () => {
    const SYM = '€£¥₺$¢©®™°±×÷≠≤≥≈∞√∑∏πΩµ←↑→↓↔✓✔✗✘★☆♥♦♣♠•·…‰§¶†‡½¼¾¹²³αβγδλσφ'.split('');
    const s = await GS.dialog('Symbol', `<div class="sym-grid">${SYM.map((c) => `<button class="symb" data-c="${esc(c)}">${esc(c)}</button>`).join('')}</div>`, [{ label: 'Close', primary: true, value: null }], { width: 460, onOpen: (sc) => sc.querySelectorAll('.symb').forEach((b) => { b.onclick = () => { if (GS.grid.editing) GS.grid.setEditorValue(GS.grid.editorValue() + b.dataset.c); else { const sh = GS.sheet(); const cur = GS.getCell(sh, sh.sel.ar, sh.sel.ac); GS.ops.enterValue(sh, sh.sel.ar, sh.sel.ac, `${cur?.f == null && cur?.v != null ? GS.grid.rawText(cur) : ''}${b.dataset.c}`); } }; }) });
    void s;
  };
  C.setGridlines = (v) => { const s = GS.sheet(); GS.tx('Gridlines', () => GS.structural(s, () => { s.gridlines = v; }, { t: 'gridlines' }), { force: true }); GS.grid.render(); };
  C.zoomToSelection = () => { const s = GS.sheet(); const g = GS.norm(s.sel); const u = GS.used(s); const r2 = Math.min(g.r2, Math.max(u.r2, g.r1 + 20)), c2 = Math.min(g.c2, Math.max(u.c2, g.c1 + 10)); const w = s.cols.pos(c2 + 1) - s.cols.pos(g.c1), h = s.rows.pos(r2 + 1) - s.rows.pos(g.r1); const sc = GS.grid.scroller(); const z = Math.max(10, Math.min(400, Math.floor(Math.min((sc.clientWidth - 60) / w, (sc.clientHeight - 40) / h) * 100))); GS.ops.setZoom(z); GS.grid.ensureVisible(g.r1, g.c1); };
  C.trace = (kind) => {
    const s = GS.sheet(); const r = s.sel.ar, c = s.sel.ac;
    const list = kind === 'pre' ? GS.calc.precedents(s, r, c).filter((g) => g.sid === s.id) : GS.calc.dependents(s, r, c).filter((x) => x.sid === s.id).map((x) => ({ r1: x.r, c1: x.c, r2: x.r, c2: x.c }));
    if (!list.length) { GS.toast(kind === 'pre' ? 'This cell has no precedents on this sheet.' : 'No formulas on this sheet depend on this cell.'); return; }
    GS.grid.extra = list.map((g) => ({ ...g, ar: g.r1, ac: g.c1 })); GS.grid.render(); GS.toast(`${list.length} ${kind === 'pre' ? 'precedent' : 'dependent'} range(s) highlighted. Click a cell to clear.`);
  };
  C.errorCheck = () => { for (const s of GS.wb.sheets) for (const [k, cell] of s.cells) if (GS.isErr(cell.v)) { const [r, c] = k.split(':').map(Number); GS.ops.switchSheet(GS.wb.sheets.indexOf(s)); GS.grid.select(r, c); GS.dialog('Error Checking', `<p>Error in cell <b>${GS.addr(r, c)}</b>: <b>${esc(cell.v.e)}</b></p><p><code>=${esc(cell.f || '')}</code></p><p class="muted">${esc({ '#DIV/0!': 'The formula divides by zero or an empty cell.', '#N/A': 'A value isn\'t available to the formula (for example a lookup found no match).', '#NAME?': 'The formula contains text it doesn\'t recognise, like a misspelled function name.', '#REF!': 'The formula refers to a cell that isn\'t valid, often because it was deleted, or it refers to itself.', '#VALUE!': 'The formula uses the wrong type of argument, like text where a number is needed.', '#NUM!': 'The formula produced a number that is too large, too small or invalid.' }[cell.v.e] || '')}</p>`); return; } GS.toast('The error check is complete for the entire workbook.'); };
  C.evaluate = () => { const s = GS.sheet(); const cell = GS.getCell(s, s.sel.ar, s.sel.ac); if (cell?.f == null) { GS.toast('The selected cell doesn\'t contain a formula.'); return; } const parts = []; cell.f.replace(/(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)/g, (m) => { const g = GS.parseRange(m.replace(/\$/g, '')); if (g && g.r1 === g.r2 && g.c1 === g.c2) parts.push(`${m} = ${GS.formatValue(GS.getCell(s, g.r1, g.c1)?.v, GS.getCell(s, g.r1, g.c1)?.s?.numFmt) || '(empty)'}`); return m; }); GS.dialog('Evaluate Formula', `<p>Reference: <b>${GS.addr(s.sel.ar, s.sel.ac)}</b></p><p><code>=${esc(cell.f)}</code></p>${parts.length ? `<p class="muted">${parts.map(esc).join('<br>')}</p>` : ''}<p>Result: <b>${esc(GS.formatValue(cell.v, cell.s?.numFmt))}</b></p>`); };
  C.circleInvalid = () => { const s = GS.sheet(); const bad = []; for (const [k, cell] of s.cells) if (cell.dv && cell.v != null && cell.v !== '' && cell.f == null && !GS.ops.validate(s, cell.dv, String(cell.v))) { const [r, c] = k.split(':').map(Number); bad.push({ r1: r, c1: c, r2: r, c2: c, ar: r, ac: c }); } if (!bad.length) { GS.toast('All data meets the validation rules.'); return; } GS.grid.extra = bad; GS.grid.render(); GS.toast(`${bad.length} cell(s) don't meet their validation rules.`); };
  C.nextNote = (show) => { const s = GS.sheet(); const notes = [...s.cells].filter(([, c]) => c.note).map(([k]) => k.split(':').map(Number)).sort((a, b) => a[0] - b[0] || a[1] - b[1]); if (!notes.length) { GS.toast('There are no notes on this sheet.'); return; } const cur = [s.sel.ar, s.sel.ac]; const nx = notes.find(([r, c]) => r > cur[0] || (r === cur[0] && c > cur[1])) || notes[0]; GS.grid.select(nx[0], nx[1]); if (show) GS.dialog(`Note in ${GS.addr(nx[0], nx[1])}`, `<p style="white-space:pre-wrap">${esc(GS.getCell(s, nx[0], nx[1]).note)}</p>`); };
  C.accessibility = () => { const issues = []; for (const s of GS.wb.sheets) { if (/^Sheet\d+$/.test(s.name) && s.cells.size) issues.push(`Sheet "${s.name}" has a default name. Give it a descriptive name.`); for (const o of s.objects) if (o.type === 'image' && !o.alt) issues.push(`A picture on "${s.name}" has no alternative text.`); if (s.merges.length) issues.push(`"${s.name}" has ${s.merges.length} merged cell range(s), which screen readers handle poorly.`); } GS.dialog('Accessibility', issues.length ? `<ul>${issues.map((x) => `<li>${esc(x)}</li>`).join('')}</ul>` : '<p>No accessibility issues found. People with disabilities should not have difficulty reading this workbook.</p>'); };
  C.resetPictureSize = () => { const o = GS.objects.current(); if (!o?.src) return; const i = new Image(); i.onload = () => { GS.tx('Reset Size', () => GS.structural(GS.sheet(), () => { o.w = i.naturalWidth; o.h = i.naturalHeight; }, { t: 'objects' })); GS.objects.render(); }; i.src = o.src; };
  C.shortcuts = () => GS.dialog('Keyboard shortcuts', `<table class="keys">${[['Ctrl+C / X / V', 'Copy / Cut / Paste'], ['Ctrl+Z / Y', 'Undo / Redo'], ['Ctrl+B / I / U', 'Bold / Italic / Underline'], ['Ctrl+1', 'Format Cells'], ['F2', 'Edit the active cell'], ['Alt+Enter', 'New line in a cell'], ['Ctrl+Enter', 'Fill the selection with the entry'], ['Alt+=', 'AutoSum'], ['Ctrl+D / Ctrl+R', 'Fill down / right'], ['Ctrl+; / Ctrl+Shift+;', 'Insert date / time'], ['Ctrl+Arrow', 'Jump to the edge of the data'], ['Ctrl+Shift+Arrow', 'Select to the edge of the data'], ['Ctrl+Space / Shift+Space', 'Select column / row'], ['Ctrl+A', 'Select region, then all'], ['Ctrl+Shift+L', 'Turn filters on or off'], ['Ctrl+F / Ctrl+H', 'Find / Replace'], ['Ctrl+G', 'Go To'], ['Ctrl+K', 'Insert link'], ['Ctrl+`', 'Show formulas'], ['F4 (while editing)', 'Toggle $ absolute references'], ['F9', 'Calculate now'], ['Ctrl+PageUp / PageDown', 'Previous / next sheet'], ['Ctrl+S', 'Save'], ['Ctrl+Mouse wheel', 'Zoom']].map(([k, d]) => `<tr><td><kbd>${esc(k)}</kbd></td><td>${esc(d)}</td></tr>`).join('')}</table>`, [{ label: 'Close', primary: true }], { width: 520 });
  C.about = () => GS.dialog('About geeSheets', '<p><b>geeSheets 1.0</b></p><p>A spreadsheet app with an Excel-style interface. Opens and saves .xlsx, .xls, .csv and .ods files, and works with Google Sheets, including spreadsheets shared with you.</p><p class="muted">Part of the gee apps. MIT licensed. Formula engine: fast-formula-parser · Excel files: ExcelJS and SheetJS · Charts: Chart.js.</p>');
  C.shareMenu = (a) => {
    const s = GS.source;
    GS.menu(a, s?.type === 'google' ? [{ label: 'Share in Google Sheets…', icon: 'group_add', run: () => window.host.openExternal(`https://docs.google.com/spreadsheets/d/${s.id}/edit?usp=sharing`) }, { label: 'Copy link', icon: 'link', run: () => { navigator.clipboard.writeText(`https://docs.google.com/spreadsheets/d/${s.id}/edit`); GS.toast('Link copied'); } }, { label: 'Open in browser', icon: 'open_in_new', run: () => window.host.openExternal(s.url || `https://docs.google.com/spreadsheets/d/${s.id}/edit`) }, '-', { label: 'Export as PDF', icon: 'picture_as_pdf', run: () => C.exportPdf({}) }, { label: 'Download a copy (.xlsx)', icon: 'download', run: () => C.saveAs('xlsx', true) }]
      : [{ label: 'Save to Google Sheets and share…', icon: 'cloud_upload', run: () => GS.google.saveAsGoogleSheet() }, '-', { label: 'Export as PDF', icon: 'picture_as_pdf', run: () => C.exportPdf({}) }, { label: 'Save a copy (.xlsx)', icon: 'save_as', run: () => C.saveAs('xlsx', true) }], { alignRight: true });
  };

  // ------------------------------------------------------------------ selection-driven UI: name box, formula bar, status
  const fx = () => $('#fxInput');
  GS.jumpTo = (ref) => {
    ref = String(ref).trim(); if (!ref) return;
    const name = GS.wb.names[ref] || Object.entries(GS.wb.names).find(([n]) => n.toLowerCase() === ref.toLowerCase())?.[1];
    const target = name || ref;
    const m = /^(?:'?(.+?)'?!)?(.+)$/.exec(target); const s = m[1] ? GS.sheetByName(m[1]) : GS.sheet();
    const g = GS.parseRange(m[2].replace(/\$/g, ''));
    if (!s || !g) {
      if (/^[A-Za-z_][\w.]*$/.test(ref) && !GS.parseAddr(ref)) { GS.wb.names[ref] = `${GS.quoteSheet(GS.sheet().name)}!${GS.rangeAddr(GS.norm(GS.sheet().sel)).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')}`; GS.setDirty(true); GS.toast(`Named the selection "${ref}".`); GS.onSelection(); return; }
      GS.toast('Reference isn\'t valid.'); return;
    }
    if (s !== GS.sheet()) GS.ops.switchSheet(GS.wb.sheets.indexOf(s));
    GS.grid.select(g.r1, g.c1, g.r2, g.c2); GS.grid.focus();
  };
  let ribT;
  GS.onSelection = () => {
    const s = GS.sheet(); const g = GS.norm(s.sel); const cell = GS.getCell(s, s.sel.ar, s.sel.ac);
    if (document.activeElement !== $('#nameBox')) {
      const named = Object.entries(GS.wb.names).find(([, d]) => { const m = /^(?:'?(.+?)'?!)?(.+)$/.exec(d); const gg = GS.parseRange(m[2].replace(/\$/g, '')); return gg && (!m[1] || m[1] === s.name) && gg.r1 === g.r1 && gg.c1 === g.c1 && gg.r2 === g.r2 && gg.c2 === g.c2; });
      const full = g.r1 === 0 && g.r2 >= GS.MAX_ROWS - 1 ? `${g.c2 - g.c1 + 1}C` : g.c1 === 0 && g.c2 >= GS.MAX_COLS - 1 ? `${g.r2 - g.r1 + 1}R` : null;
      $('#nameBox').value = named ? named[0] : GS.grid._dragging && (g.r2 > g.r1 || g.c2 > g.c1) ? `${g.r2 - g.r1 + 1}R x ${g.c2 - g.c1 + 1}C` : full && GS.grid._dragging ? full : GS.addr(s.sel.ar, s.sel.ac);
    }
    if (!GS.grid.editing && document.activeElement !== fx()) fx().value = cell ? (cell.f != null ? `=${cell.f}` : GS.grid.rawText(cell)) : '';
    $('#fxCancel').classList.toggle('dis', !GS.grid.editing); $('#fxEnter').classList.toggle('dis', !GS.grid.editing);
    $('#stMode').textContent = GS.grid.editing ? (GS.grid.editing.mode === 'edit' ? 'Edit' : 'Enter') : GS.calc.pending ? 'Calculate' : GS.readOnly ? 'Read-Only' : GS.sheet().protected ? 'Protected' : 'Ready';
    GS.updateStatus();
    clearTimeout(ribT); ribT = setTimeout(() => GS.ribbon.render(), 80);
  };
  GS.updateStatus = () => {
    const s = GS.sheet(); const ranges = GS.grid.selRanges(); let sum = 0, cnt = 0, num = 0, scanned = 0; let fmt = null;
    for (const g0 of ranges) { const u = GS.used(s); const g = { r1: g0.r1, c1: g0.c1, r2: Math.min(g0.r2, u.r2), c2: Math.min(g0.c2, u.c2) }; for (let r = g.r1; r <= g.r2 && scanned < 200000; r++) { if (s.rows.size(r) === 0) continue; for (let c = g.c1; c <= g.c2; c++, scanned++) { const cell = GS.getCell(s, r, c); if (!cell || cell.v == null || cell.v === '') continue; cnt++; if (typeof cell.v === 'number') { sum += cell.v; num++; fmt = fmt || cell.s?.numFmt; } } } }
    const single = ranges.length === 1 && ranges[0].r1 === ranges[0].r2 && ranges[0].c1 === ranges[0].c2;
    const f = (v) => GS.formatValue(v, fmt && !GS.isDateFmt(fmt) ? fmt : null);
    $('#stAgg').innerHTML = !single && cnt > 1 ? `${num ? `<span><b>Average:</b> ${esc(f(sum / num))}</span>` : ''}<span><b>Count:</b> ${cnt}</span>${num ? `<span><b>Sum:</b> ${esc(f(sum))}</span>` : ''}` : '';
    const z = s.zoom || 100; $('#zPct').textContent = `${z}%`; $('#zoomSlider').value = z;
  };
  GS.onEditChange = (v) => { if (document.activeElement !== fx()) fx().value = v; GS.onSelection?.(); };

  function initFormulaBar() {
    const f = fx();
    f.addEventListener('focus', () => { if (!GS.grid.editing && !GS.readOnly) { GS.grid.startEdit(null); f.focus(); } });
    f.addEventListener('input', () => { if (!GS.grid.editing) GS.grid.startEdit(''); GS.grid.setEditorValue(f.value); GS.autocomplete(f); GS.grid.positionEditor(); });
    f.addEventListener('keydown', (e) => {
      if (GS.autocompleteKey(e)) return;
      if (e.key === 'Enter' && !e.altKey) { e.preventDefault(); GS.grid.setEditorValue(f.value); GS.grid.commit(e.shiftKey ? -1 : 1, 0); }
      else if (e.key === 'Enter' && e.altKey) { e.preventDefault(); const p = f.selectionStart; f.setRangeText('\n', p, f.selectionEnd, 'end'); GS.grid.setEditorValue(f.value); }
      else if (e.key === 'Escape') { e.preventDefault(); GS.grid.cancel(); GS.onSelection(); }
      else if (e.key === 'Tab') { e.preventDefault(); GS.grid.setEditorValue(f.value); GS.grid.commit(0, 1); }
      else if (e.key === 'F4') { e.preventDefault(); GS.ops.cycleAbsolute(f); GS.grid.setEditorValue(f.value); }
    });
    $('#fxCancel').onclick = () => { GS.grid.cancel(); GS.onSelection(); };
    $('#fxEnter').onclick = () => { GS.grid.setEditorValue(fx().value); GS.grid.commit(); };
    $('#fxInsert').onclick = () => GS.dialogs.insertFunction();
    $('#fxExpand').onclick = () => { $('#fxBar').classList.toggle('expanded'); $('#fxExpand .ms').textContent = $('#fxBar').classList.contains('expanded') ? 'expand_less' : 'expand_more'; GS.grid.render(); };
    const nb = $('#nameBox');
    nb.addEventListener('focus', () => nb.select());
    nb.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); GS.jumpTo(nb.value); } if (e.key === 'Escape') { GS.onSelection(); GS.grid.focus(); } });
    nb.addEventListener('blur', () => GS.onSelection());
    $('#nameBoxDd').onclick = () => { const names = Object.keys(GS.wb.names); GS.menu($('.namebox'), names.length ? names.map((n) => ({ label: n, icon: 'label', run: () => GS.jumpTo(n) })) : [{ label: '(no defined names)', disabled: true }]); };
  }

  // ------------------------------------------------------------------ sheet tabs
  GS.renderTabs = () => {
    const box = $('#sheetTabs'); box.innerHTML = '';
    GS.wb.sheets.forEach((s, i) => {
      if (s.hidden) return;
      const t = document.createElement('div'); t.className = `stab${i === GS.wb.active ? ' on' : ''}`; t.draggable = true; t.dataset.i = i;
      t.innerHTML = `${s.tabColor ? `<i class="tc" style="background:${s.tabColor}"></i>` : ''}<span>${esc(s.name)}</span>`;
      t.onclick = () => GS.ops.switchSheet(i);
      t.ondblclick = () => renameInline(t, i);
      t.oncontextmenu = (e) => { e.preventDefault(); GS.ops.switchSheet(i); tabMenu(e, i); };
      t.ondragstart = (e) => { e.dataTransfer.setData('text/x-sheet', String(i)); };
      t.ondragover = (e) => { e.preventDefault(); t.classList.add('drag-over'); };
      t.ondragleave = () => t.classList.remove('drag-over');
      t.ondrop = (e) => { e.preventDefault(); t.classList.remove('drag-over'); const from = +e.dataTransfer.getData('text/x-sheet'); if (Number.isFinite(from)) GS.ops.moveSheet(from, i); };
      box.appendChild(t);
    });
    box.querySelector('.stab.on')?.scrollIntoView({ inline: 'nearest' });
  };
  function renameInline(t, i) {
    if (GS.readOnly) return; const s = GS.wb.sheets[i];
    t.innerHTML = `<input value="${esc(s.name)}">`; const inp = t.querySelector('input'); inp.focus(); inp.select();
    const done = (ok) => { if (ok) GS.ops.renameSheet(i, inp.value); GS.renderTabs(); GS.grid.focus(); };
    inp.onkeydown = (e) => { e.stopPropagation(); if (e.key === 'Enter') done(true); if (e.key === 'Escape') done(false); };
    inp.onblur = () => done(true);
  }
  function tabMenu(e, i) {
    const s = GS.wb.sheets[i]; const hidden = GS.wb.sheets.filter((x) => x.hidden);
    GS.menu(GS.at(e.clientX, e.clientY), [{ label: 'Insert...', icon: 'note_add', run: () => GS.ops.addSheet() }, { label: 'Delete', icon: 'delete', run: () => GS.ops.deleteSheet(i) }, { label: 'Rename', icon: 'edit', run: () => renameInline($(`.stab[data-i="${i}"]`), i) }, { label: 'Duplicate', icon: 'content_copy', run: () => GS.ops.duplicateSheet(i) }, '-', { label: s.protected ? 'Unprotect Sheet' : 'Protect Sheet', icon: 'lock', run: () => GS.ops.protectSheet() }, { label: 'Tab Color', icon: 'palette', sub: [['#C00000', 'Dark Red'], ['#FF0000', 'Red'], ['#FFC000', 'Orange'], ['#FFFF00', 'Yellow'], ['#92D050', 'Light Green'], ['#00B050', 'Green'], ['#00B0F0', 'Light Blue'], ['#0070C0', 'Blue'], ['#7030A0', 'Purple'], [null, 'No Color']].map(([c, l]) => ({ label: l, icon: c ? `<i class="cf-preview" style="background:${c};width:16px"></i>` : 'block', run: () => GS.ops.tabColor(i, c) })) }, '-', { label: 'Hide', run: () => GS.ops.hideSheet(i, true) }, { label: 'Unhide...', disabled: !hidden.length, sub: hidden.length ? hidden.map((x) => ({ label: x.name, run: () => GS.ops.hideSheet(GS.wb.sheets.indexOf(x), false) })) : null }, '-', { label: 'Select All Sheets', disabled: true }]);
  }

  // ------------------------------------------------------------------ title bar, QAT, status bar
  function initChrome() {
    $('#wcMin').onclick = () => window.host?.minimize(); $('#wcMax').onclick = async () => { const m = await window.host?.maximize(); $('#wcMax .ms').textContent = m ? 'filter_none' : 'crop_square'; }; $('#wcClose').onclick = () => window.host?.closeWindow();
    window.host?.on('win:max', (m) => { $('#wcMax .ms').textContent = m ? 'filter_none' : 'crop_square'; });
    $$('.qb[data-cmd]').forEach((b) => { b.onclick = () => { ({ save: () => C.save(), undo: GS.undo, redo: GS.redo })[b.dataset.cmd](); GS.grid.focus(); }; });
    $('.qb[data-menu="undoList"]').onclick = (e) => GS.menu(e.currentTarget, GS.history.undo.length ? GS.history.undo.slice(-12).reverse().map((t, i) => ({ label: t.label, run: () => { for (let k = 0; k <= i; k++) GS.undo(); } })) : [{ label: "Can't Undo", disabled: true }]);
    $('.qb[data-menu="qat"]').onclick = (e) => GS.menu(e.currentTarget, [{ header: 'Customize Quick Access Toolbar' }, { label: 'New', icon: 'note_add', run: () => C.newBook() }, { label: 'Open', icon: 'folder_open', run: () => C.open() }, { label: 'Save', icon: 'save', run: () => C.save() }, { label: 'Print', icon: 'print', run: () => GS.showBackstage('print') }, { label: 'Sort Ascending', icon: 'arrow_upward', run: () => GS.ops.quickSort(false) }, { label: 'Sort Descending', icon: 'arrow_downward', run: () => GS.ops.quickSort(true) }]);
    $('#autosaveWrap').onclick = () => { if (GS.source?.type === 'google' || GS.source?.type === 'drivefile') { GS.toast('Google files are always saved automatically.'); return; } GS.setAutosave(!GS.autosave); };
    $('#avatar').onclick = () => GS.showBackstage('account');
    $('#zOut').onclick = () => GS.ops.setZoom((GS.sheet().zoom || 100) - 10); $('#zIn').onclick = () => GS.ops.setZoom((GS.sheet().zoom || 100) + 10);
    $('#zoomSlider').oninput = (e) => GS.ops.setZoom(+e.target.value); $('#zPct').onclick = () => GS.ribbon.TABS.view && document.querySelector('[data-t="view"]') && GS.cmd.zoomDialog?.();
    $$('#status [data-view]').forEach((b) => { b.onclick = () => { if (b.dataset.view !== 'normal') GS.showBackstage('print'); }; });
    $('#sAdd').onclick = () => GS.ops.addSheet(); $('#sPrev').onclick = () => GS.ops.switchSheet(Math.max(0, GS.wb.active - 1)); $('#sNext').onclick = () => GS.ops.switchSheet(Math.min(GS.wb.sheets.length - 1, GS.wb.active + 1));
    // "Tell me" search over ribbon commands
    const tell = $('#tellMe');
    tell.addEventListener('input', () => {
      const q = tell.value.trim().toLowerCase(); $('.tell-results')?.remove(); if (!q) return;
      const cmds = [['Sort A to Z', () => GS.ops.quickSort(false)], ['Sort Z to A', () => GS.ops.quickSort(true)], ['Filter', () => GS.ops.toggleFilter()], ['Freeze panes', () => GS.ops.freeze('panes')], ['Freeze top row', () => GS.ops.freeze('row')], ['Insert chart', () => GS.objects.insertChart('column')], ['Insert picture', () => GS.objects.insertImage()], ['Insert function', () => GS.dialogs.insertFunction()], ['Format cells', () => GS.dialogs.formatCells()], ['Conditional formatting', () => GS.dialogs.cfManage()], ['Data validation', () => GS.dialogs.dataValidation()], ['Dropdown list', () => GS.dialogs.dataValidation()], ['Checkbox', () => C.insertCheckbox()], ['Remove duplicates', () => GS.ops.removeDuplicates()], ['Text to columns', () => GS.ops.textToColumns()], ['Merge and center', () => GS.ops.merge('center')], ['Wrap text', () => GS.ops.toggleWrap()], ['AutoSum', () => GS.ops.autoSum('SUM')], ['Find and replace', () => GS.dialogs.find(true)], ['Go to', () => GS.dialogs.goTo()], ['Name manager', () => GS.dialogs.nameManager()], ['Show formulas', () => GS.ops.toggleFormulas()], ['Insert note', () => GS.dialogs.note()], ['Hyperlink', () => GS.dialogs.link()], ['Protect sheet', () => GS.ops.protectSheet()], ['Print', () => GS.showBackstage('print')], ['Export PDF', () => C.exportPdf({})], ['Save to Google Sheets', () => GS.google.saveAsGoogleSheet()], ['Sign in with Google', () => GS.showBackstage('account')], ['Open Google Sheets', () => GS.showBackstage('open')], ['Keyboard shortcuts', () => C.shortcuts()], ['Insert row', () => GS.ops.insert('rows')], ['Delete row', () => GS.ops.remove('rows')], ['Insert column', () => GS.ops.insert('cols')], ['Delete column', () => GS.ops.remove('cols')], ['Format as table', () => C.formatAsTable(['#4472C4', '#D9E1F2'])], ['Zoom to selection', () => C.zoomToSelection()]];
      const hits = cmds.filter(([l]) => l.toLowerCase().includes(q)).slice(0, 8);
      const box = document.createElement('div'); box.className = 'tell-results';
      box.innerHTML = hits.length ? hits.map(([l], i) => `<div class="mi" data-i="${i}">${ic('bolt')}<span class="ml">${esc(l)}</span></div>`).join('') : `<div class="mi dis">${ic('search_off')}<span class="ml">No commands found</span></div>`;
      tell.parentElement.appendChild(box);
      box.querySelectorAll('[data-i]').forEach((m) => { m.onmousedown = (e) => { e.preventDefault(); box.remove(); tell.value = ''; hits[+m.dataset.i][1](); }; });
    });
    tell.addEventListener('keydown', (e) => { if (e.key === 'Enter') $('.tell-results [data-i]')?.dispatchEvent(new MouseEvent('mousedown')); if (e.key === 'Escape') { tell.value = ''; $('.tell-results')?.remove(); GS.grid.focus(); } });
    tell.addEventListener('blur', () => setTimeout(() => $('.tell-results')?.remove(), 150));
  }
  GS.renderAccountChip = () => {
    const st = GS.google.state; const a = $('#avatar');
    if (st?.signedIn && st.user) { a.title = `${st.user.name || ''}\n${st.user.email || ''}`; a.innerHTML = st.user.picture ? `<img src="${esc(st.user.picture)}" referrerpolicy="no-referrer" style="width:30px;height:30px;border-radius:50%">` : `<b>${esc((st.user.name || st.user.email || '?')[0].toUpperCase())}</b>`; }
    else { a.title = 'Account'; a.innerHTML = ic('person'); }
  };

  // ------------------------------------------------------------------ clipboard & global keys
  function initClipboard() {
    const active = () => document.activeElement === GS.grid.scroller() && !GS.grid.editing;
    document.addEventListener('copy', (e) => { if (active()) GS.ops.copy(false, e); });
    document.addEventListener('cut', (e) => { if (active() && !GS.readOnly) GS.ops.copy(true, e); });
    document.addEventListener('paste', (e) => {
      if (!active()) return; e.preventDefault();
      const items = [...(e.clipboardData?.items || [])]; const img = items.find((x) => x.type.startsWith('image/'));
      if (img && !e.clipboardData.getData('text/plain')) { const f = img.getAsFile(); GS.readAsDataUrl(f).then((url) => { const i = new Image(); i.onload = () => GS.objects.add({ id: GS.uid('img'), type: 'image', anchor: { r: GS.sheet().sel.ar, c: GS.sheet().sel.ac, dx: 0, dy: 0 }, w: Math.min(600, i.naturalWidth), h: Math.round(Math.min(600, i.naturalWidth) * i.naturalHeight / i.naturalWidth), src: url }); i.src = url; }); return; }
      GS.ops.paste(e);
    });
    document.addEventListener('keydown', (e) => {
      if (GS.backstageOpen() && e.key === 'Escape' && !$('.modal-scrim')) { e.preventDefault(); if (!$('#backstage').classList.contains('start')) GS.hideBackstage(); }
      if ((e.ctrlKey || e.metaKey) && e.key === 'F1') { e.preventDefault(); GS.ribbonCollapsed = !GS.ribbonCollapsed; GS.ribbon.render(); }
      if (e.key === 'Escape' && GS.painter) { GS.painter = null; GS.ribbon.update(); }
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's' && document.activeElement !== GS.grid.scroller()) { e.preventDefault(); C.save(); }
    });
    document.addEventListener('mouseup', (e) => { if (GS.painter && e.target.closest?.('#gridScroll')) setTimeout(() => GS.ops.applyPainter(), 0); });
    // drop files onto the window
    document.addEventListener('dragover', (e) => { if ([...e.dataTransfer.types].includes('Files')) e.preventDefault(); });
    document.addEventListener('drop', async (e) => { const f = e.dataTransfer.files?.[0]; if (!f) return; e.preventDefault(); if (/^image\//.test(f.type)) { const url = await GS.readAsDataUrl(f); const i = new Image(); i.onload = () => GS.objects.add({ id: GS.uid('img'), type: 'image', anchor: { r: GS.sheet().sel.ar, c: GS.sheet().sel.ac, dx: 0, dy: 0 }, w: Math.min(500, i.naturalWidth), h: Math.round(Math.min(500, i.naturalWidth) * i.naturalHeight / i.naturalWidth), src: url }); i.src = url; return; } if (GS.dirty && !(await GS.saveGuard())) return; C.openBuffer(await f.arrayBuffer(), f.name, null); });
  }

  // ------------------------------------------------------------------ closing the window
  function initClose() {
    window.host?.on('app:requestClose', async () => {
      if (GS.grid.editing) GS.grid.commit();
      if (GS.google.pending?.()) { GS.busy('Saving your changes to Google…'); try { await GS.google.flush(); } catch { /* shown */ } GS.busy(); if (GS.google.pending()) { const ok = await GS.confirm('geeSheets', 'Some changes haven\'t reached Google yet. Close anyway?', 'Close'); if (!ok) return; } }
      const dirty = GS.dirty && GS.source?.type !== 'google' && GS.source?.type !== 'drivefile';
      const r = await window.host.confirmClose({ dirty, name: GS.file.name });
      if (r === 'save') { if (await C.save()) window.host.forceClose(); }
    });
    window.host?.on('file:opened', async (f) => { if (GS.dirty && !(await GS.saveGuard())) return; C.openBuffer(f.data, f.name, f.path); });
  }

  // ------------------------------------------------------------------ self-test (used for automated verification)
  GS.selftest = async (b64, name, wantPngs) => {
    const report = {};
    if (b64) { const bin = atob(b64); const buf = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) buf[i] = bin.charCodeAt(i); await C.openBuffer(buf.buffer, name || 'test.xlsx', null); }
    else GS.loadWorkbook(GS.TEMPLATES.find((t) => t.id === 'budget').build(), { name: 'Budget' });
    GS.hideBackstage(); await new Promise((r) => setTimeout(r, 400));
    report.sheets = GS.wb.sheets.length; report.cells = GS.wb.sheets.reduce((a, s) => a + s.cells.size, 0); report.formulas = GS.wb.sheets.reduce((a, s) => a + [...s.cells.values()].filter((c) => c.f != null).length, 0);
    report.errors = GS.wb.sheets.reduce((a, s) => a + [...s.cells.values()].filter((c) => GS.isErr(c.v)).length, 0); report.merges = GS.wb.sheets.reduce((a, s) => a + s.merges.length, 0); report.objects = GS.wb.sheets.reduce((a, s) => a + s.objects.length, 0); report.cf = GS.wb.sheets.reduce((a, s) => a + s.cf.length, 0); report.dv = GS.wb.sheets.reduce((a, s) => a + [...s.cells.values()].filter((c) => c.dv).length, 0);
    const s0 = GS.wb.sheets[0]; report.text = []; for (let r = 0; r < 14; r++) { const row = []; for (let c = 0; c < 10; c++) { const cell = GS.getCell(s0, r, c); row.push(GS.formatValue(cell?.v, cell?.s?.numFmt)); } report.text.push(row); }
    const errs = []; for (const s of GS.wb.sheets) for (const [k, c] of s.cells) if (GS.isErr(c.v) && errs.length < 10) errs.push(`${s.name}!${GS.addr(...k.split(':').map(Number))}=${c.v.e} (${c.f})`); report.errorCells = errs;
    const pngs = [];
    if (wantPngs) { GS.grid.renderNow(); await new Promise((r) => setTimeout(r, 300)); pngs.push(await window.host.capture({ x: 0, y: 0, width: innerWidth, height: innerHeight })); }
    const buf = await GS.io.writeXlsx(); const xlsx = GS.bufToDataUrl(buf, 'application/octet-stream').split(',')[1];
    return { report, pngs, xlsx };
  };

  // Google sync test (only meaningful with GEESHEETS_GOOGLE_MOCK pointing at scripts/mock-google.js)
  GS.gtest = async () => {
    const out = { steps: [] }; const step = (n, ok, info) => out.steps.push({ n, ok: !!ok, ...(info !== undefined ? { info } : {}) });
    const wait = (ms) => new Promise((r) => setTimeout(r, ms));
    const until = async (fn, ms = 20000) => { const t = Date.now(); while (Date.now() - t < ms) { if (await fn()) return true; await wait(200); } return false; };
    await window.host.google.setClient({ clientId: 'test-client.apps.googleusercontent.com', clientSecret: 'secret' });
    const st = await GS.google.signIn(); step('signIn', st.signedIn && st.user?.email === 'test.user@example.com', st.user?.email);
    const recent = await GS.google.list('recent'); step('listRecent', recent.length === 2, recent.map((f) => f.name));
    const shared = await GS.google.list('shared'); step('listShared', shared.length === 1 && shared[0].name === 'Shared Budget');
    await GS.google.open(recent.find((f) => f.id === 'sheet1'));
    const s = GS.sheet(); const v = (a, sh = GS.sheet()) => { const p = GS.parseAddr(a); return GS.getCell(sh, p.r, p.c); };
    step('openValues', v('C2')?.v === 'Pastry Corp Mongolia' && v('G2')?.v === 16 && v('G3')?.v === 123, { G2: v('G2')?.v, G3: v('G3')?.v });
    step('dropdownChips', v('E2')?.dv?.type === 'list' && v('E2').dv.values.length === 4 && v('E2').dv.chips === true);
    step('checkbox', v('F4')?.dv?.type === 'checkbox' && v('F4').v === true);
    step('frozenMergeWidth', s.frozen.rows === 1 && s.merges.length === 1 && s.cols.size(2) === 180, { frozen: s.frozen, merges: s.merges.length, w: s.cols.size(2) });
    step('styles', v('A1')?.s?.font?.bold === true && !!v('A1').s.fill);
    // edits, like a person would make them
    GS.ops.enterValue(s, 1, 1, 'TURKEY');
    GS.ops.toggleCheckbox(1, 5);
    GS.ops.enterValue(s, 4, 6, '=SUM(D2:D4)*2');
    GS.grid.select(0, 0); GS.ops.toggleFont('italic');
    GS.ops.insertRows(2, 1);
    await GS.ops.renameSheet(0, 'Tracker');
    GS.ops.setColWidth([1], 150);
    GS.ops.addSheet('Notes'); GS.ops.enterValue(GS.sheet(), 0, 0, 'new sheet text'); GS.ops.switchSheet(0);
    step('localAfterEdits', v('B2')?.v === 'TURKEY' && v('G6')?.f === 'SUM(D2:D5)*2' && v('C4')?.v === 'Seven Nuga Resort', { G6: v('G6')?.f, C4: v('C4')?.v });
    step('flushed', await until(() => !GS.google.pending(), 20000));
    await wait(3500); // the post-save refresh
    // someone else edits the sheet: the change should appear without doing anything
    await window.host.google.api({ method: 'POST', url: 'https://www.googleapis.com/__remoteEdit' });
    step('remoteRefresh', await until(() => GS.getCell(GS.sheet(), 1, 2)?.v === 'Edited by Ayşe', 30000), GS.getCell(GS.sheet(), 1, 2)?.v);
    step('keptEditsAfterRefresh', v('B2')?.v === 'TURKEY' && GS.sheet().name === 'Tracker' && GS.wb.sheets.length === 2);
    // a spreadsheet shared view-only
    await GS.google.open(shared[0]);
    step('sharedReadOnly', GS.readOnly === true && /view-only/.test(GS.readOnlyReason), GS.readOnlyReason);
    GS.ops.enterValue(GS.sheet(), 0, 0, 'should not change');
    step('sharedNotEdited', v('A1')?.v === 'Income');
    await wait(1500);
    out.ok = out.steps.every((x) => x.ok);
    return out;
  };

  // ------------------------------------------------------------------ init
  window.addEventListener('DOMContentLoaded', async () => {
    GS.autosave = localStorage.getItem('gs-autosave') === '1';
    GS.applyChrome();
    GS.wb = GS.newWorkbook();
    GS.grid.init(); GS.objects.init(); initFormulaBar(); initChrome(); initClipboard(); initClose();
    GS.loadWorkbook(GS.wb, { name: 'Book1' });
    GS.google.refreshStatus();
    GS.showBackstage('home', true);
    window.addEventListener('resize', () => GS.ribbon.update());
  });
})(window.GS);
