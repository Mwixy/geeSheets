'use strict';
/* geeSheets — calculation engine (fast-formula-parser + dependency tracking) */
(function (GS) {
  const { FormulaParser, DepParser, FormulaError } = window.FFP;
  const C = GS.calc = { auto: true, showFormulas: false };
  const VOLATILE = /\b(NOW|TODAY|RAND|RANDBETWEEN|OFFSET|INDIRECT|CELL|INFO)\s*\(/i;
  const refs = new Map(); // "sid|r:c" -> [{sid,r1,c1,r2,c2}] | null (unknown)
  const volatile = new Set(); // "sid|r:c"
  let pass = null; // { dirty:Set, busy:Set }

  const sk = (sh, k) => `${sh.id}|${k}`;
  const toVal = (v) => (v == null ? null : GS.isErr(v) ? new FormulaError(v.e) : v);
  const clampRange = (sh, r1, c1, r2, c2) => { const u = GS.used(sh); return [r1, c1, Math.min(r2, Math.max(u.r2, r1)), Math.min(c2, Math.max(u.c2, c1))]; };

  function cellValue(sh, r, c) {
    const k = GS.key(r, c); const cell = sh.cells.get(k);
    if (!cell) return null;
    if (cell.f != null && pass && pass.dirty.has(sk(sh, k))) { const pos = parser.position; evaluate(sh, r, c); parser.position = pos; }
    return toVal(cell.v);
  }

  // custom functions missing from the parser (args are {value, isArray, isRangeRef, isCellRef, omitted})
  const flat = (a) => (Array.isArray(a?.value) ? a.value.flat() : [a?.value]);
  const scalar = (a) => (Array.isArray(a?.value) ? a.value[0][0] : a?.value);
  const crit = (v, c) => {
    const m = /^(<=|>=|<>|<|>|=)?(.*)$/.exec(String(c)); const op = m[1] || '='; let t = m[2];
    const n = Number(t); const isNum = t !== '' && Number.isFinite(n);
    const x = typeof v === 'number' ? v : (isNum && v !== '' && v != null && Number.isFinite(+v) ? +v : v);
    if (isNum) t = n;
    const eq = () => (typeof t === 'string' ? (t.includes('*') || t.includes('?') ? new RegExp(`^${t.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.')}$`, 'i').test(String(v ?? '')) : String(v ?? '').toLowerCase() === t.toLowerCase()) : x === t);
    switch (op) { case '=': return eq(); case '<>': return !eq(); case '<': return x < t; case '>': return x > t; case '<=': return x <= t; case '>=': return x >= t; default: return false; }
  };
  const ifsAgg = (fn) => (range, ...pairs) => { const vals = flat(range); const out = []; vals.forEach((v, i) => { for (let p = 0; p < pairs.length; p += 2) { if (!crit(flat(pairs[p])[i], scalar(pairs[p + 1]))) return; } if (typeof v === 'number') out.push(v); }); return out.length ? fn(out) : 0; };
  const FUNCS = {
    IFS: (...a) => { for (let i = 0; i < a.length; i += 2) if (scalar(a[i])) return scalar(a[i + 1]); return new FormulaError('#N/A'); },
    SWITCH: (expr, ...a) => { const v = scalar(expr); for (let i = 0; i + 1 < a.length; i += 2) if (scalar(a[i]) === v) return scalar(a[i + 1]); return a.length % 2 ? scalar(a[a.length - 1]) : new FormulaError('#N/A'); },
    TEXTJOIN: (d, ign, ...a) => { const sep = String(scalar(d) ?? ''); const skip = !!scalar(ign); return a.flatMap(flat).filter((v) => !(skip && (v == null || v === ''))).map((v) => (v == null ? '' : String(v))).join(sep); },
    CONCAT: (...a) => a.flatMap(flat).map((v) => (v == null ? '' : String(v))).join(''),
    MAXIFS: (range, ...p) => ifsAgg((x) => Math.max(...x))(range, ...p), MINIFS: (range, ...p) => ifsAgg((x) => Math.min(...x))(range, ...p),
    XLOOKUP: (look, arr, ret, nf) => { const v = scalar(look); const a = flat(arr); const r = ret.value; const i = a.findIndex((x) => (typeof v === 'string' && typeof x === 'string' ? x.toLowerCase() === v.toLowerCase() : x === v)); if (i < 0) return nf && !nf.omitted ? scalar(nf) : new FormulaError('#N/A'); return Array.isArray(r) ? (r.length === 1 ? r[0][i] : r[i][0]) : r; },
    UNIQUE: (a) => [...new Set(flat(a))][0], SEQUENCE: () => 1,
    ISOWEEKNUM: (d) => { const dt = GS.serialToDate(scalar(d)); const t = new Date(Date.UTC(dt.getUTCFullYear(), dt.getUTCMonth(), dt.getUTCDate())); const day = t.getUTCDay() || 7; t.setUTCDate(t.getUTCDate() + 4 - day); return Math.ceil(((t - Date.UTC(t.getUTCFullYear(), 0, 1)) / 86400000 + 1) / 7); },
  };

  if (GS.extraFunctions) Object.assign(FUNCS, GS.extraFunctions(FormulaError));

  const parser = new FormulaParser({
    functions: FUNCS,
    onCell: ({ sheet, row, col }) => { const sh = GS.sheetByName(sheet) || GS.sheet(); return cellValue(sh, row - 1, col - 1); },
    onRange: ({ sheet, from, to }) => {
      const sh = GS.sheetByName(sheet) || GS.sheet();
      const [r1, c1, r2, c2] = clampRange(sh, from.row - 1, from.col - 1, to.row - 1, to.col - 1);
      const out = [];
      for (let r = r1; r <= r2; r++) { const rw = []; for (let c = c1; c <= c2; c++) rw.push(cellValue(sh, r, c)); out.push(rw); }
      const res = out.length ? out : [[null]];
      res.full = (to.row - from.row + 1) * (to.col - from.col + 1); // cells in the range before trimming to the used area (COUNTBLANK)
      return res;
    },
    onVariable: (name, sheet) => {
      const def = GS.wb.names[name] || GS.wb.names[name.toUpperCase()];
      if (!def) return undefined;
      const m = /^(?:'?(.+?)'?!)?(.+)$/.exec(def); const g = GS.parseRange(m[2]); if (!g) return undefined;
      const sh = m[1] || sheet;
      return g.r1 === g.r2 && g.c1 === g.c2 ? { sheet: sh, row: g.r1 + 1, col: g.c1 + 1 } : { sheet: sh, from: { row: g.r1 + 1, col: g.c1 + 1 }, to: { row: g.r2 + 1, col: g.c2 + 1 } };
    },
  });
  // Functions that need the parser itself: CHOOSE gets the context first; OFFSET and INDIRECT return references.
  const val1 = (ctx, a) => { if (a == null) return undefined; const v = ctx.utils.extractRefValue(a).val; return Array.isArray(v) ? v[0][0] : v; };
  const refErr = () => new FormulaError('#REF!');
  parser.funsNeedContextAndNoDataRetrieve.push('OFFSET', 'ISFORMULA');
  parser.functions.CHOOSE = (ctx, idx, ...opts) => { const i = Math.trunc(Number(Array.isArray(idx.value) ? idx.value[0][0] : idx.value)); if (!(i >= 1 && i <= opts.length)) return new FormulaError('#VALUE!'); return opts[i - 1].value; };
  parser.functions.OFFSET = (ctx, base, rows, cols, height, width) => {
    const ref = base?.ref; if (!ref) return new FormulaError('#VALUE!');
    const from = ref.from || { row: ref.row, col: ref.col }; const to = ref.to || from;
    const n = (a, d) => { const v = val1(ctx, a); return v == null || v === '' ? d : Math.trunc(Number(v)); };
    const dr = n(rows, 0), dc = n(cols, 0); const h = n(height, to.row - from.row + 1), w = n(width, to.col - from.col + 1);
    if (![dr, dc, h, w].every(Number.isFinite) || h < 1 || w < 1) return refErr();
    const r1 = from.row + dr, c1 = from.col + dc; if (r1 < 1 || c1 < 1 || r1 + h - 1 > 1048576 || c1 + w - 1 > 16384) return refErr();
    return h === 1 && w === 1 ? { ref: { sheet: ref.sheet, row: r1, col: c1 } } : { ref: { sheet: ref.sheet, from: { row: r1, col: c1 }, to: { row: r1 + h - 1, col: c1 + w - 1 } } };
  };
  parser.functions.INDIRECT = (ctx, text, a1) => {
    const t = String((Array.isArray(text?.value) ? text.value[0][0] : text?.value) ?? '').trim(); const style = a1 && !a1.omitted ? !!(Array.isArray(a1.value) ? a1.value[0][0] : a1.value) : true;
    const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(t); const sheet = m ? (m[1] ? m[1].replace(/''/g, "'") : m[2]) : ctx.position?.sheet; let addr = m ? m[3] : t;
    if (m && !GS.sheetByName(sheet)) return refErr();
    let g;
    if (!style) { const rc = /^R(\d+)C(\d+)(?::R(\d+)C(\d+))?$/i.exec(addr); if (!rc) return refErr(); g = { r1: rc[1] - 1, c1: rc[2] - 1, r2: (rc[3] || rc[1]) - 1, c2: (rc[4] || rc[2]) - 1 }; } else {
      const nm = GS.wb.names[addr] || GS.wb.names[addr.toUpperCase()]; if (nm) return parser.functions.INDIRECT(ctx, { value: nm }, a1);
      g = GS.parseRange(addr.replace(/\$/g, ''));
    }
    if (!g) return refErr();
    return g.r1 === g.r2 && g.c1 === g.c2 ? { ref: { sheet, row: g.r1 + 1, col: g.c1 + 1 } } : { ref: { sheet, from: { row: g.r1 + 1, col: g.c1 + 1 }, to: { row: g.r2 + 1, col: g.c2 + 1 } } };
  };
  parser.functions.ISFORMULA = (ctx, a) => { const r = a?.ref; if (!r) return new FormulaError('#VALUE!'); const sh = GS.sheetByName(r.sheet) || GS.sheet(); const p = r.from || r; return GS.getCell(sh, p.row - 1, p.col - 1)?.f != null; };
  // Names the parser lists but never implemented are left out of autocomplete and the function count.
  const STUBS = new Set(Object.keys(parser.functions).filter((nm) => { if (FUNCS[nm] || ['CHOOSE', 'OFFSET', 'INDIRECT', 'ISFORMULA', 'DATEDIF'].includes(nm)) return false; const d = { value: 1, isArray: false }; try { const ctxFirst = parser.funsNeedContext.includes(nm) || parser.funsNeedContextAndNoDataRetrieve.includes(nm); return (ctxFirst ? parser.functions[nm](parser, d, d, d, d) : parser.functions[nm](d, d, d, d)) === undefined; } catch { return false; } }));
  const dep = new DepParser({ onVariable: (name, sheet) => parser.onVariable?.(name, sheet) });
  C.functionNames = () => [...new Set([...Object.keys(parser.functions || {}), ...Object.keys(FUNCS)])].filter((n) => !STUBS.has(n)).sort();
  C.unimplemented = () => [...STUBS].sort();

  function computeRefs(sh, r, c, f) {
    const id = sk(sh, GS.key(r, c));
    if (VOLATILE.test(f)) volatile.add(id); else volatile.delete(id);
    try {
      const list = dep.parse(f, { sheet: sh.name, row: r + 1, col: c + 1 });
      refs.set(id, list.map((x) => { const s = GS.sheetByName(x.sheet) || sh; return x.from ? { sid: s.id, r1: x.from.row - 1, c1: x.from.col - 1, r2: x.to.row - 1, c2: x.to.col - 1 } : { sid: s.id, r1: x.row - 1, c1: x.col - 1, r2: x.row - 1, c2: x.col - 1 }; }));
    } catch { refs.set(id, null); }
  }

  function evaluate(sh, r, c) {
    const k = GS.key(r, c); const id = sk(sh, k); const cell = sh.cells.get(k);
    if (!cell || cell.f == null) return;
    if (pass.busy.has(id)) { cell.v = GS.ERR('#REF!'); cell.circ = true; pass.circular = true; return; }
    pass.busy.add(id);
    // Bring out-of-date inputs up to date first: the parser is not re-entrant, so computing them
    // from inside parse() (via onCell) would clobber the outer formula's state.
    const pre = refs.get(id);
    if (pre) for (const g of pre) {
      const psh = GS.wb.sheets.find((s) => s.id === g.sid); if (!psh) continue;
      const size = (g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1);
      if (size <= 4096) { for (let rr = g.r1; rr <= g.r2; rr++) for (let cc = g.c1; cc <= g.c2; cc++) { const pid = sk(psh, GS.key(rr, cc)); if (pass.dirty.has(pid) && !pass.busy.has(pid)) evaluate(psh, rr, cc); } }
      else for (const pid of [...pass.dirty]) { const [s2, k2] = pid.split('|'); if (s2 !== String(psh.id) || pass.busy.has(pid)) continue; const [rr, cc] = k2.split(':').map(Number); if (rr >= g.r1 && rr <= g.r2 && cc >= g.c1 && cc <= g.c2 && pass.dirty.has(pid)) evaluate(psh, rr, cc); }
    }
    let v;
    try {
      v = parser.parse(cell.f, { sheet: sh.name, row: r + 1, col: c + 1 }, true);
    } catch (e) { v = e instanceof FormulaError ? e : new FormulaError('#NAME?'); }
    if (Array.isArray(v)) v = Array.isArray(v[0]) ? v[0][0] : v[0];
    if (v instanceof FormulaError) v = GS.ERR(v.error || String(v.message || '#VALUE!'));
    if (v == null) v = 0;
    if (typeof v === 'object' && !GS.isErr(v)) v = v.value ?? 0;
    // Google-only functions: keep the value Google calculated
    if (GS.isErr(v) && (v.e === '#NAME?' || v.e === '#ERROR!') && cell.ev !== undefined) v = cell.ev;
    cell.v = v; delete cell.circ;
    pass.busy.delete(id); pass.dirty.delete(id);
  }

  function run(dirty) {
    pass = { dirty, busy: new Set(), circular: false };
    for (const id of [...dirty]) {
      if (!pass.dirty.has(id)) continue;
      const [sidS, k] = id.split('|'); const sh = GS.wb.sheets.find((s) => String(s.id) === sidS); if (!sh) { pass.dirty.delete(id); continue; }
      const [r, c] = k.split(':').map(Number); evaluate(sh, r, c);
    }
    const circ = pass.circular; pass = null;
    if (circ && !C._warned) { C._warned = true; GS.toast('There are one or more circular references where a formula refers to its own cell.', 5000); }
  }

  // full rebuild (after load). keepRemote: trust values Google already calculated
  C.rebuild = (opts = {}) => {
    refs.clear(); volatile.clear();
    const dirty = new Set();
    for (const sh of GS.wb.sheets) for (const [k, cell] of sh.cells) {
      if (cell.f == null) continue;
      const [r, c] = k.split(':').map(Number); computeRefs(sh, r, c, cell.f);
      if (opts.noRecalc) continue;
      if (!(opts.keepRemote && cell.ev !== undefined)) dirty.add(sk(sh, k));
      else cell.v = cell.ev;
    }
    if (dirty.size) run(dirty);
  };

  function dependentsOf(changed) { // changed: [{sid,r,c}]
    const out = new Set(); const queue = [...changed];
    while (queue.length) {
      const x = queue.pop();
      for (const [id, list] of refs) {
        if (out.has(id)) continue;
        if (list == null ? false : list.some((g) => g.sid === x.sid && x.r >= g.r1 && x.r <= g.r2 && x.c >= g.c1 && x.c <= g.c2)) {
          out.add(id); const [sidS, k] = id.split('|'); const [r, c] = k.split(':').map(Number); queue.push({ sid: +sidS, r, c });
        }
      }
    }
    return out;
  }

  // called after edits: cells = [{sh, r, c}]
  C.changed = (cells) => {
    const dirty = new Set();
    for (const { sh, r, c } of cells) {
      const k = GS.key(r, c); const cell = sh.cells.get(k); const id = sk(sh, k);
      if (cell?.f != null) { computeRefs(sh, r, c, cell.f); dirty.add(id); } else { refs.delete(id); volatile.delete(id); }
    }
    if (!C.auto) { C.pending = true; return; }
    for (const id of dependentsOf(cells.map(({ sh, r, c }) => ({ sid: sh.id, r, c })))) dirty.add(id);
    volatile.forEach((id) => dirty.add(id));
    if (dirty.size) run(dirty);
  };
  C.recalcAll = () => { C.pending = false; const d = new Set(); for (const sh of GS.wb.sheets) for (const [k, cell] of sh.cells) if (cell.f != null) d.add(sk(sh, k)); run(d); };
  C.recalcSheet = (sh) => { const d = new Set(); for (const [k, cell] of sh.cells) if (cell.f != null) d.add(sk(sh, k)); run(d); };
  // one-off evaluation (formula bar preview, conditional formatting, data validation)
  C.evalFormula = (f, sh = GS.sheet(), r = 0, c = 0) => {
    const own = !pass; if (own) pass = { dirty: new Set(), busy: new Set() };
    try { let v = parser.parse(f.replace(/^=/, ''), { sheet: sh.name, row: r + 1, col: c + 1 }, true); if (Array.isArray(v)) v = v[0]?.[0] ?? v[0]; if (v instanceof FormulaError) return GS.ERR(v.error); return v; } catch (e) { return GS.ERR(e instanceof FormulaError ? e.error : '#NAME?'); } finally { if (own) pass = null; }
  };
  C.precedents = (sh, r, c) => refs.get(sk(sh, GS.key(r, c))) || [];
  C.dependents = (sh, r, c) => [...dependentsOf([{ sid: sh.id, r, c }])].map((id) => { const [sidS, k] = id.split('|'); const [rr, cc] = k.split(':').map(Number); return { sid: +sidS, r: rr, c: cc }; });
  C.parser = parser;
})(window.GS);
