'use strict';
/* geeSheets — workbook model, addresses, values, number formats, undo/redo */
(function (GS) {
  // ------------------------------------------------------------------ addresses (0-based r/c internally)
  GS.MAX_ROWS = 1048576; GS.MAX_COLS = 16384;
  const colName = GS.colName = (c) => { let s = ''; c += 1; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };
  const colIndex = GS.colIndex = (s) => { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; };
  GS.addr = (r, c) => `${colName(c)}${r + 1}`;
  GS.rangeAddr = (g) => (g.r1 === g.r2 && g.c1 === g.c2 ? GS.addr(g.r1, g.c1) : `${GS.addr(g.r1, g.c1)}:${GS.addr(g.r2, g.c2)}`);
  GS.parseAddr = (s) => { const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(String(s).trim()); return m ? { r: +m[2] - 1, c: colIndex(m[1]) } : null; };
  GS.parseRange = (s) => {
    s = String(s).trim().replace(/^.*!/, '');
    const parts = s.split(':');
    if (parts.length === 1) { const a = GS.parseAddr(parts[0]); return a ? { r1: a.r, c1: a.c, r2: a.r, c2: a.c } : null; }
    const colOnly = /^\$?([A-Za-z]{1,3})$/; const rowOnly = /^\$?(\d+)$/;
    if (colOnly.test(parts[0]) && colOnly.test(parts[1])) { const a = colIndex(parts[0].replace('$', '')), b = colIndex(parts[1].replace('$', '')); return { r1: 0, c1: Math.min(a, b), r2: GS.MAX_ROWS - 1, c2: Math.max(a, b) }; }
    if (rowOnly.test(parts[0]) && rowOnly.test(parts[1])) { const a = +parts[0].replace('$', '') - 1, b = +parts[1].replace('$', '') - 1; return { r1: Math.min(a, b), c1: 0, r2: Math.max(a, b), c2: GS.MAX_COLS - 1 }; }
    const a = GS.parseAddr(parts[0]), b = GS.parseAddr(parts[1]);
    return a && b ? { r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) } : null;
  };
  GS.norm = (g) => ({ r1: Math.min(g.r1, g.r2), c1: Math.min(g.c1, g.c2), r2: Math.max(g.r1, g.r2), c2: Math.max(g.c1, g.c2) });
  GS.inRange = (g, r, c) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2;
  const key = GS.key = (r, c) => `${r}:${c}`;

  // ------------------------------------------------------------------ axis (row heights / column widths, hidden)
  class Axis {
    constructor(def) { this.def = def; this.sizes = new Map(); this.hidden = new Set(); this._k = null; }
    size(i) { return this.hidden.has(i) ? 0 : (this.sizes.get(i) ?? this.def); }
    set(i, px) { if (px == null || Math.round(px) === this.def) this.sizes.delete(i); else this.sizes.set(i, Math.max(0, Math.round(px))); this._k = null; }
    hide(i, on) { if (on) this.hidden.add(i); else this.hidden.delete(i); this._k = null; }
    keys() { if (!this._k) { const s = new Set([...this.sizes.keys(), ...this.hidden]); this._k = [...s].sort((a, b) => a - b); } return this._k; }
    pos(i) { let p = i * this.def; for (const k of this.keys()) { if (k >= i) break; p += this.size(k) - this.def; } return p; }
    indexAt(px) {
      // walk overrides; between them sizes are uniform
      let base = 0, idx = 0;
      for (const k of this.keys()) {
        const span = (k - idx) * this.def;
        if (px < base + span) return idx + Math.floor((px - base) / this.def);
        base += span; idx = k;
        const sz = this.size(k);
        if (px < base + sz) return k;
        base += sz; idx = k + 1;
      }
      return idx + Math.floor((px - base) / this.def);
    }
    shift(at, n) { // insert (n>0) or delete (n<0) indices at `at`
      const ns = new Map(); for (const [k, v] of this.sizes) { if (n < 0 && k >= at && k < at - n) continue; ns.set(k >= at ? k + n : k, v); }
      const nh = new Set(); for (const k of this.hidden) { if (n < 0 && k >= at && k < at - n) continue; nh.add(k >= at ? k + n : k); }
      this.sizes = ns; this.hidden = nh; this._k = null;
    }
    toJSON() { return { def: this.def, sizes: [...this.sizes], hidden: [...this.hidden] }; }
    static from(o, def) { const a = new Axis(o?.def ?? def); (o?.sizes || []).forEach(([k, v]) => a.sizes.set(k, v)); (o?.hidden || []).forEach((k) => a.hidden.add(k)); return a; }
  }
  GS.Axis = Axis;

  // ------------------------------------------------------------------ sheets & workbook
  let sid = 1;
  GS.newSheet = (name, opts = {}) => ({
    id: opts.id ?? sid++, gid: opts.gid ?? null, name, cells: new Map(), rows: new Axis(20), cols: new Axis(64),
    merges: [], frozen: { rows: 0, cols: 0 }, cf: [], filter: null, tabColor: null, gridlines: true, headings: true,
    objects: [], hidden: false, rtl: false, zoom: 100, sel: { r1: 0, c1: 0, r2: 0, c2: 0, ar: 0, ac: 0 }, scroll: { x: 0, y: 0 }, protected: false,
    page: { orient: 'portrait', size: 'A4', margins: 'normal', fit: false, printGridlines: false, area: null },
  });
  GS.newWorkbook = (opts = {}) => {
    const wb = { sheets: [GS.newSheet('Sheet1')], active: 0, names: {}, props: { title: '', author: localStorage.getItem('gs-author') || '' }, theme: 'Office', ...opts };
    return wb;
  };
  GS.sheet = () => GS.wb.sheets[GS.wb.active];
  GS.sheetByName = (n) => GS.wb.sheets.find((s) => s.name.toLowerCase() === String(n).toLowerCase());
  GS.getCell = (sh, r, c) => sh.cells.get(key(r, c));
  GS.used = (sh) => { let r2 = -1, c2 = -1; for (const [k, v] of sh.cells) { if (v.v == null && v.f == null && !v.s) continue; const i = k.indexOf(':'); const r = +k.slice(0, i), c = +k.slice(i + 1); if (r > r2) r2 = r; if (c > c2) c2 = c; } return { r2, c2 }; };
  GS.mergeAt = (sh, r, c) => sh.merges.find((m) => GS.inRange(m, r, c));
  GS.isEmpty = (cell) => !cell || ((cell.v == null || cell.v === '') && cell.f == null);

  // ------------------------------------------------------------------ errors & values
  GS.ERR = (e) => ({ e });
  GS.isErr = (v) => v && typeof v === 'object' && typeof v.e === 'string';
  GS.toNumber = (v) => (typeof v === 'number' ? v : typeof v === 'boolean' ? +v : v == null || v === '' ? 0 : Number.isFinite(+v) ? +v : NaN);

  // dates: Excel serial (1900 system, with the 1900 leap-year bug)
  const EPOCH = Date.UTC(1899, 11, 30);
  GS.dateToSerial = (d) => (d.getTime() - EPOCH) / 86400000 - (d.getTimezoneOffset ? 0 : 0);
  GS.serialToDate = (n) => new Date(EPOCH + Math.round(n * 86400000));
  GS.ymdToSerial = (y, m, d) => (Date.UTC(y, m - 1, d) - EPOCH) / 86400000;

  // Parse what the user typed into a value (+ optional number format), like Excel does.
  GS.parseInput = (raw) => {
    const s = String(raw);
    if (s === '') return { v: null };
    if (s.startsWith("'")) return { v: s.slice(1), text: true };
    const t = s.trim();
    if (/^(true|false)$/i.test(t)) return { v: /^true$/i.test(t) };
    if (/^[#][A-Z/0!?]+[!?A]?$/.test(t) && ['#DIV/0!', '#N/A', '#NAME?', '#NULL!', '#NUM!', '#REF!', '#VALUE!'].includes(t.toUpperCase())) return { v: GS.ERR(t.toUpperCase()) };
    const L = GS.locale;
    let m = /^([-+]?)([$€£₺¥])\s?([\d.,]+)$/.exec(t) || /^([-+]?)([\d.,]+)\s?([€₺$£])$/.exec(t);
    if (m) { const digits = /\d/.test(m[3]) ? m[3] : m[2]; const js = GS.localNumber(digits); if (js != null) { const sym = /[$€£₺¥]/.exec(t)[0]; const sign = m[1] === '-' ? -1 : 1; return { v: sign * parseFloat(js), fmt: sym === '$' ? '"$"#,##0.00' : sym === '€' ? '#,##0.00 "€"' : sym === '₺' ? '"₺"#,##0.00' : `"${sym}"#,##0.00` }; } }
    m = /^%?\s?([-+]?[\d.,]+)\s?%?$/.exec(t);
    if (m && /%/.test(t)) { const js = GS.localNumber(m[1]); if (js != null) return { v: parseFloat(js) / 100, fmt: js.includes('.') ? '0.00%' : '0%' }; }
    const js = GS.localNumber(t);
    if (js != null) { const n = parseFloat(js); const grouped = t.includes(L.decimal === ',' ? '.' : ','); return { v: n, fmt: grouped ? (js.includes('.') ? '#,##0.00' : '#,##0') : null }; }
    if (/^[-+]?\d+(\.\d+)?[eE][-+]?\d+$/.test(t)) return { v: parseFloat(t) };
    // dates: 2026-03-30, 30.03.2026, 30/03/2026, 3/30/2026, 30-03-2026
    m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(t);
    if (m) return { v: GS.ymdToSerial(+m[1], +m[2], +m[3]), fmt: 'yyyy-mm-dd' };
    m = /^(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})$/.exec(t);
    if (m) {
      let a = +m[1], b = +m[2], y = +m[3]; if (y < 100) y += 2000;
      const dayFirst = GS.locale.dayFirst;
      let d = dayFirst ? a : b, mo = dayFirst ? b : a;
      if (mo > 12 && d <= 12) [d, mo] = [mo, d];
      if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) return { v: GS.ymdToSerial(y, mo, d), fmt: GS.locale.dateFmt };
    }
    m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(am|pm)?$/i.exec(t);
    if (m) { let h = +m[1]; if (m[4]) { if (/pm/i.test(m[4]) && h < 12) h += 12; if (/am/i.test(m[4]) && h === 12) h = 0; } return { v: (h * 3600 + +m[2] * 60 + +(m[3] || 0)) / 86400, fmt: m[3] ? 'h:mm:ss' : 'h:mm' }; }
    return { v: s };
  };
  // Number/date conventions follow the system locale, like Excel does (e.g. Turkish: 3,5 and 30.03.2026).
  GS.setLocale = (lang = navigator.language || 'en-US') => {
    let decimal = '.', thousands = ',', dateSep = '/', order = 'mdy';
    try {
      const parts = new Intl.NumberFormat(lang).formatToParts(12345.6); decimal = parts.find((p) => p.type === 'decimal')?.value || '.'; thousands = parts.find((p) => p.type === 'group')?.value || (decimal === ',' ? '.' : ',');
      if (/\s/.test(thousands)) thousands = ' ';
      // the system short date (e.g. tr: d.MM.yyyy -> "2.09.1900", en-US: M/d/yyyy): single-digit day & month reveal padding
      var sp = new Intl.DateTimeFormat(lang, { dateStyle: 'short' }).formatToParts(new Date(2026, 0, 2));
      dateSep = sp.find((p) => p.type === 'literal')?.value?.trim() || '/'; order = sp.filter((p) => p.type === 'day' || p.type === 'month' || p.type === 'year').map((p) => p.type[0]).join('');
    } catch { /* keep defaults */ }
    const tok = (p) => (p.type === 'day' ? (p.value.length > 1 ? 'dd' : 'd') : p.type === 'month' ? (p.value.length > 1 ? 'mm' : 'm') : 'yyyy');
    const dateFmt = sp ? sp.filter((p) => p.type === 'day' || p.type === 'month' || p.type === 'year').map(tok).join(dateSep) : 'm/d/yyyy';
    GS.locale = { lang, decimal, thousands, dateSep, order, dayFirst: order[0] === 'd', dateFmt, system: true };
  };
  GS.setLocale(localStorage.getItem('gs-locale') === 'en-US' ? 'en-US' : undefined);
  const swapSep = (s) => (GS.locale.decimal === ',' ? s.replace(/[.,]/g, (ch) => (ch === '.' ? ',' : '.')) : s);
  // turns a locale number like "1.200,5" into JS form "1200.5" (returns null if it isn't a plain number)
  GS.localNumber = (t) => {
    const L = GS.locale; const d = L.decimal === ',' ? ',' : '.'; const g = L.decimal === ',' ? '.' : ',';
    const esc = (x) => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const re = new RegExp(`^[-+]?(\\d+|\\d{1,3}(${esc(g)}\\d{3})+)(${esc(d)}\\d+)?$`); const re2 = new RegExp(`^[-+]?${esc(d)}\\d+$`);
    if (!re.test(t) && !re2.test(t)) return null;
    return t.split(g).join('').replace(d, '.');
  };

  // ------------------------------------------------------------------ number formatting (SheetJS SSF)
  const fmtCache = new Map();
  GS.formatValue = (v, fmt) => {
    if (v == null) return '';
    if (GS.isErr(v)) return v.e;
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v === 'string') { if (fmt && fmt.includes('@') && fmt !== '@') { try { return XLSX.SSF.format(fmt, v); } catch { return v; } } return v; }
    if (typeof v !== 'number' || !Number.isFinite(v)) return String(v);
    if (!fmt || fmt === 'General') return swapSep(GS.generalNumber(v));
    // SSF reads "." after mm as fractional seconds; Excel treats it as a literal in date formats like dd.mm.yyyy
    let f = fmtCache.get(fmt); if (f === undefined) { f = GS.isDateFmt(fmt) ? fmt.replace(/(?<!\\)\.(?!0)/g, '\\.') : fmt; fmtCache.set(fmt, f); }
    let out;
    try { out = XLSX.SSF.format(f, v); } catch { try { out = XLSX.SSF.format(f.replace(/#,(?=[0#])/g, '#'), v); } catch { return swapSep(GS.generalNumber(v)); } }
    // like Excel: "/" in a date format is the system date separator; numbers use the system decimal/thousands signs
    if (GS.isDateFmt(fmt)) return GS.locale.dateSep !== '/' ? out.replace(/\//g, GS.locale.dateSep) : out;
    return swapSep(out);
  };
  GS.numberToEdit = (v) => swapSep(String(+v.toPrecision(15)));
  GS.generalNumber = (v, maxLen = 11) => {
    if (Number.isInteger(v) && Math.abs(v) < 1e11) return String(v);
    const a = Math.abs(v);
    if (a !== 0 && (a >= 1e11 || a < 1e-9)) return v.toExponential(5).replace(/\.?0+e/, 'E').replace('e', 'E').replace(/E([+-])(\d)$/, 'E$10$2');
    let s = String(+v.toPrecision(10));
    if (s.length > maxLen) s = String(+v.toFixed(Math.max(0, maxLen - String(Math.trunc(v)).length - 1)));
    return s;
  };
  GS.isDateFmt = (fmt) => !!fmt && /(^|[^"\\])[dmyhs]/i.test(fmt.replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '')) && !/^[#0.,%E+-]+$/.test(fmt);
  GS.NUMFMTS = [
    { id: 'General', label: 'General', fmt: 'General', icon: 'tag' }, { id: 'Number', label: 'Number', fmt: '0.00', icon: 'pin' },
    { id: 'Currency', label: 'Currency', fmt: '"₺"#,##0.00', icon: 'payments' }, { id: 'Accounting', label: 'Accounting', fmt: '_-"₺"* #,##0.00_-;-"₺"* #,##0.00_-;_-"₺"* "-"??_-;_-@_-', icon: 'account_balance' },
    { id: 'ShortDate', label: 'Short Date', fmt: () => GS.locale.dateFmt, icon: 'calendar_today' }, { id: 'LongDate', label: 'Long Date', fmt: 'dddd, d mmmm yyyy', icon: 'calendar_month' },
    { id: 'Time', label: 'Time', fmt: 'h:mm:ss', icon: 'schedule' }, { id: 'Percentage', label: 'Percentage', fmt: '0.00%', icon: 'percent' },
    { id: 'Fraction', label: 'Fraction', fmt: '# ?/?', icon: 'calculate' }, { id: 'Scientific', label: 'Scientific', fmt: '0.00E+00', icon: 'science' }, { id: 'Text', label: 'Text', fmt: '@', icon: 'text_fields' },
  ];
  GS.fmtOf = (x) => (typeof x.fmt === 'function' ? x.fmt() : x.fmt);

  // ------------------------------------------------------------------ styles (plain objects; empty = default)
  GS.DEFAULT_FONT = { name: 'Aptos Narrow', size: 11, color: '#000000' };
  GS.FONT_LIST = ['Aptos Narrow', 'Aptos', 'Aptos Display', 'Calibri', 'Calibri Light', 'Arial', 'Arial Black', 'Cambria', 'Candara', 'Comic Sans MS', 'Consolas', 'Constantia', 'Corbel', 'Courier New', 'Georgia', 'Impact', 'Lucida Console', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana', 'Roboto', 'Open Sans', 'Lato', 'Montserrat'];
  GS.fontCss = (name) => { const n = name || GS.DEFAULT_FONT.name; const fb = /Aptos Narrow|Calibri|Arial Narrow/.test(n) ? "'Aptos Narrow','Calibri','Arial Narrow','Liberation Sans Narrow','Arial',sans-serif" : /Courier|Consolas|Mono|Lucida Console/.test(n) ? 'monospace' : /Times|Cambria|Georgia|Constantia|serif/i.test(n) ? 'serif' : "'Segoe UI','Arial',sans-serif"; return `'${n}',${fb}`; };
  GS.cloneStyle = (s) => (s ? JSON.parse(JSON.stringify(s)) : {});
  GS.mergeStyle = (base, patch) => {
    const s = GS.cloneStyle(base);
    for (const [k, v] of Object.entries(patch)) {
      if (v === null) delete s[k];
      else if (typeof v === 'object' && !Array.isArray(v)) { s[k] = { ...(s[k] || {}), ...v }; for (const [kk, vv] of Object.entries(s[k])) if (vv === null || vv === undefined) delete s[k][kk]; if (!Object.keys(s[k]).length) delete s[k]; }
      else s[k] = v;
    }
    return Object.keys(s).length ? s : null;
  };

  // ------------------------------------------------------------------ cell mutation + undo/redo + change notifications
  // Every edit goes through GS.tx(label, fn). Inside, use GS.setCell/... which record undo patches and sync ops.
  const H = GS.history = { undo: [], redo: [], cur: null };
  GS.listeners = new Set(); // fn(op) — used by Google sync, calc, UI
  GS.emit = (op) => { GS.listeners.forEach((fn) => { try { fn(op); } catch (e) { console.error(e); } }); };
  GS.tx = (label, fn, opts = {}) => {
    if (H.cur) return fn();
    if (GS.readOnly && !opts.force) { GS.toast(GS.readOnlyReason || 'This workbook is read-only.'); return; }
    H.cur = { label, patches: [], sheet: GS.wb.active, sel: { ...GS.sheet().sel } };
    let res;
    try { res = fn(); } finally {
      const t = H.cur; H.cur = null;
      if (t.patches.length) { H.undo.push(t); if (H.undo.length > 300) H.undo.shift(); H.redo = []; GS.setDirty(true); GS.emit({ t: 'tx', label }); }
      GS.afterChange?.(t);
    }
    return res;
  };
  const rec = (p) => { if (H.cur) H.cur.patches.push(p); };
  const snapCell = (c) => (c ? { ...c, s: c.s ? GS.cloneStyle(c.s) : c.s, dv: c.dv ? JSON.parse(JSON.stringify(c.dv)) : c.dv } : null);
  // patch = partial cell: { v, f, s, note, link, dv }  (undefined = keep, null = clear)
  GS.setCell = (sh, r, c, patch, opts = {}) => {
    const k = key(r, c); const old = sh.cells.get(k) || null;
    let cell = old ? { ...old } : {};
    for (const [p, val] of Object.entries(patch)) { if (val === undefined) continue; if (val === null) delete cell[p]; else cell[p] = val; }
    if ('f' in patch && patch.f == null) delete cell.ev; // a typed value replaces a formula
    if ('v' in patch && !('f' in patch)) { delete cell.f; delete cell.ev; }
    const empty = cell.v == null && cell.f == null && !cell.s && !cell.note && !cell.link && !cell.dv;
    rec({ t: 'cell', sid: sh.id, k, before: snapCell(old), after: empty ? null : snapCell(cell) });
    if (empty) sh.cells.delete(k); else sh.cells.set(k, cell);
    if (!opts.silent) GS.emit({ t: 'cell', sh, r, c, fields: Object.keys(patch) });
    return cell;
  };
  // structural changes (insert/delete rows, merges, sheet props): record whole-sheet snapshot
  GS.snapshotSheet = (sh) => ({ cells: new Map([...sh.cells].map(([k, v]) => [k, snapCell(v)])), rows: Axis.from(sh.rows.toJSON()), cols: Axis.from(sh.cols.toJSON()), merges: JSON.parse(JSON.stringify(sh.merges)), frozen: { ...sh.frozen }, cf: JSON.parse(JSON.stringify(sh.cf)), filter: sh.filter ? JSON.parse(JSON.stringify(sh.filter)) : null, objects: JSON.parse(JSON.stringify(sh.objects)), name: sh.name, tabColor: sh.tabColor, gridlines: sh.gridlines, hidden: sh.hidden, page: JSON.parse(JSON.stringify(sh.page)) });
  GS.restoreSheet = (sh, snap) => { Object.assign(sh, { cells: new Map([...snap.cells].map(([k, v]) => [k, snapCell(v)])), rows: Axis.from(snap.rows.toJSON()), cols: Axis.from(snap.cols.toJSON()), merges: JSON.parse(JSON.stringify(snap.merges)), frozen: { ...snap.frozen }, cf: JSON.parse(JSON.stringify(snap.cf)), filter: snap.filter ? JSON.parse(JSON.stringify(snap.filter)) : null, objects: JSON.parse(JSON.stringify(snap.objects)), name: snap.name, tabColor: snap.tabColor, gridlines: snap.gridlines, hidden: snap.hidden, page: JSON.parse(JSON.stringify(snap.page)) }); };
  GS.structural = (sh, fn, op) => {
    if (op) GS.emit({ t: 'pre', sh }); // lets Google sync send pending cell edits before rows/cols move
    const before = GS.snapshotSheet(sh);
    fn();
    rec({ t: 'sheet', sid: sh.id, before, after: GS.snapshotSheet(sh), op: op || null });
    if (op) GS.emit({ ...op, sh });
  };
  GS.wbOp = (fn, op) => { // add/remove/reorder sheets
    if (op) GS.emit({ t: 'pre' });
    const before = { sheets: [...GS.wb.sheets], active: GS.wb.active };
    fn();
    rec({ t: 'wb', before, after: { sheets: [...GS.wb.sheets], active: GS.wb.active } });
    if (op) GS.emit(op);
  };
  function applyPatch(p, dir) {
    if (p.t === 'wb') { const s = p[dir]; GS.wb.sheets = [...s.sheets]; GS.wb.active = Math.min(s.active, GS.wb.sheets.length - 1); return; }
    const sh = GS.wb.sheets.find((s) => s.id === p.sid); if (!sh) return;
    if (p.t === 'cell') { const v = p[dir]; if (v) sh.cells.set(p.k, snapCell(v)); else sh.cells.delete(p.k); const [r, c] = p.k.split(':').map(Number); GS.emit({ t: 'cell', sh, r, c, fields: ['v', 'f', 's', 'note', 'link', 'dv'], undo: true }); }
    else if (p.t === 'sheet') { if (p.op) GS.emit({ t: 'pre', sh }); GS.restoreSheet(sh, p[dir]); GS.emit({ t: 'replay', sh, op: p.op, undo: dir === 'before' }); }
  }
  GS.undo = () => {
    const t = H.undo.pop(); if (!t) return;
    for (let i = t.patches.length - 1; i >= 0; i--) applyPatch(t.patches[i], 'before');
    H.redo.push(t); GS.wb.active = Math.min(t.sheet, GS.wb.sheets.length - 1); GS.sheet().sel = { ...t.sel };
    GS.setDirty(true); GS.emit({ t: 'undo' }); GS.afterChange?.(t, true);
  };
  GS.redo = () => {
    const t = H.redo.pop(); if (!t) return;
    t.patches.forEach((p) => applyPatch(p, 'after'));
    H.undo.push(t); GS.wb.active = Math.min(t.sheet, GS.wb.sheets.length - 1);
    GS.setDirty(true); GS.emit({ t: 'redo' }); GS.afterChange?.(t, true);
  };
  GS.clearHistory = () => { H.undo = []; H.redo = []; };

  // ------------------------------------------------------------------ formula reference shifting (copy/fill/insert)
  // Moves relative A1 references by (dr, dc); skips string literals; keeps $-absolute parts.
  GS.shiftFormula = (f, dr, dc) => f.replace(/("(?:[^"]|"")*")|((?:'[^']+'|[A-Za-z_][\w.]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\w(])/g, (m, str, sheet, d1, col, d2, row) => {
    if (str) return str;
    let c = colIndex(col), r = +row - 1;
    if (!d1) c += dc; if (!d2) r += dr;
    if (c < 0 || r < 0) return '#REF!';
    return `${sheet || ''}${d1}${colName(c)}${d2}${r + 1}`;
  });
  // Adjusts references after inserting/deleting rows or columns on `sheetName` (axis 'r'|'c', at index, n>0 insert, n<0 delete).
  GS.adjustRefs = (f, sheetName, ownSheet, axis, at, n) => f.replace(/("(?:[^"]|"")*")|((?:'([^']+)'|([A-Za-z_][\w.]*))!)?(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\w(])/g, (m, str, sheetPart, qs, us, d1, col, d2, row) => {
    if (str) return str;
    const target = qs || us || ownSheet;
    if (String(target).toLowerCase() !== String(sheetName).toLowerCase()) return m;
    let c = colIndex(col), r = +row - 1;
    if (axis === 'r') { if (r >= at) { if (n < 0 && r < at - n) return '#REF!'; r += n; } }
    else if (c >= at) { if (n < 0 && c < at - n) return '#REF!'; c += n; }
    return `${sheetPart || ''}${d1}${colName(c)}${d2}${r + 1}`;
  });
  GS.quoteSheet = (n) => (/^[A-Za-z_][\w.]*$/.test(n) && !GS.parseAddr(n) ? n : `'${n.replace(/'/g, "''")}'`);

  // ------------------------------------------------------------------ dirty / title
  GS.dirty = false;
  GS.setDirty = (d) => { GS.dirty = d; GS.updateTitle?.(); };
})(window.GS = window.GS || {});
