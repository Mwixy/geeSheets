'use strict';
/* geeSheets: worksheet functions that fast-formula-parser lists but leaves empty, or does not have.
   Each argument arrives as { value, isArray, isRangeRef, isCellRef, omitted }; ranges and arrays are 2-D. */
(function (GS) {
  GS.extraFunctions = (FormulaError) => {
    const E = (c) => new FormulaError(c);
    const isE = (x) => x instanceof FormulaError;
    const isArr = (a) => Array.isArray(a?.value);
    const grid = (a) => (isArr(a) ? a.value : [[a?.value]]);
    const flat = (a) => grid(a).flat();
    const omitted = (a) => !a || a.omitted;
    const sc = (a) => { const v = isArr(a) ? a.value[0][0] : a?.value; if (isE(v)) throw v; return v; };
    const numOf = (v) => {
      if (isE(v)) throw v;
      if (typeof v === 'number') return v;
      if (typeof v === 'boolean') return v ? 1 : 0;
      if (v == null || v === '') return 0;
      const s = String(v).trim(); const n = Number(s.replace(/%$/, ''));
      if (s !== '' && Number.isFinite(n)) return /%$/.test(s) ? n / 100 : n;
      const d = GS.parseInput ? GS.parseInput(s) : null; if (d && typeof d.v === 'number') return d.v;
      throw E('#VALUE!');
    };
    const num = (a, def) => (omitted(a) ? (def === undefined ? 0 : def) : numOf(sc(a)));
    const str = (a, def = '') => { if (omitted(a)) return def; const v = sc(a); return v == null ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : typeof v === 'number' ? GS.formatValue(v).replace(GS.locale?.decimal || '.', '.') : String(v); };
    const bool = (a, def = false) => (omitted(a) ? def : !!numOf(sc(a)));
    // numbers for statistics: ranges keep only numbers (the "A" variants also count text as 0 and booleans as 1/0)
    const nums = (args, A = false) => {
      const out = [];
      for (const a of args) {
        if (omitted(a)) continue;
        if (isArr(a) || a.isRangeRef || a.isCellRef) {
          for (const v of flat(a)) { if (isE(v)) throw v; if (typeof v === 'number') out.push(v); else if (A && typeof v === 'boolean') out.push(v ? 1 : 0); else if (A && typeof v === 'string') out.push(0); }
        } else out.push(numOf(a.value));
      }
      return out;
    };
    const sum = (x) => x.reduce((s, v) => s + v, 0);
    const mean = (x) => sum(x) / x.length;
    const variance = (x, sample) => { const n = x.length; if (n < (sample ? 2 : 1)) throw E('#DIV/0!'); const m = mean(x); return sum(x.map((v) => (v - m) ** 2)) / (sample ? n - 1 : n); };
    const sorted = (x) => [...x].sort((p, q) => p - q);

    // criteria matching shared by the *IFS functions (same rules as COUNTIF)
    const crit = (v, c) => {
      if (typeof c === 'number' || typeof c === 'boolean') return v === c || (typeof v === 'string' && v !== '' && Number(v) === c);
      const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(String(c ?? '')); const op = m[1] || '='; let t = m[2];
      const n = Number(t); const isNum = t.trim() !== '' && Number.isFinite(n);
      if (isNum) t = n; else if (/^(true|false)$/i.test(t)) t = /^true$/i.test(t);
      const eq = () => {
        if (typeof t === 'number') return typeof v === 'number' ? v === t : typeof v === 'string' && v.trim() !== '' && Number(v) === t;
        if (typeof t === 'boolean') return v === t;
        if (t === '') return v == null || v === '';
        if (/[*?]/.test(t)) return new RegExp(`^${t.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/~\*/g, '\u0001').replace(/~\?/g, '\u0002').replace(/\*/g, '[\\s\\S]*').replace(/\?/g, '.').replace(/\u0001/g, '\\*').replace(/\u0002/g, '\\?')}$`, 'i').test(String(v ?? ''));
        return String(v ?? '').toLowerCase() === String(t).toLowerCase();
      };
      if (op === '=') return eq();
      if (op === '<>') return !eq();
      if (typeof t === 'number') { if (typeof v !== 'number') return false; return op === '<' ? v < t : op === '>' ? v > t : op === '<=' ? v <= t : v >= t; }
      if (typeof v !== 'string') return false;
      const s = v.toLowerCase(), u = String(t).toLowerCase();
      return op === '<' ? s < u : op === '>' ? s > u : op === '<=' ? s <= u : s >= u;
    };
    const ifsMask = (pairs, len) => {
      if (pairs.length % 2) throw E('#VALUE!');
      const mask = new Array(len).fill(true);
      for (let p = 0; p < pairs.length; p += 2) { const r = flat(pairs[p]); if (r.length !== len) throw E('#VALUE!'); const c = sc(pairs[p + 1]); r.forEach((v, i) => { if (mask[i] && !crit(v, c)) mask[i] = false; }); }
      return mask;
    };
    const ifsNums = (range, pairs) => { const vals = flat(range); const mask = ifsMask(pairs, vals.length); return vals.filter((v, i) => mask[i] && typeof v === 'number'); };

    // lookup helpers
    const cmp = (a, b) => { // Excel ordering: numbers < text < booleans
      const rank = (x) => (typeof x === 'number' ? 0 : typeof x === 'string' ? 1 : typeof x === 'boolean' ? 2 : 3);
      if (rank(a) !== rank(b)) return rank(a) - rank(b);
      if (typeof a === 'string') { const x = a.toLowerCase(), y = b.toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; }
      return a < b ? -1 : a > b ? 1 : 0;
    };
    const matchIndex = (v, arr, type) => {
      if (type === 0) {
        if (typeof v === 'string' && /[*?~]/.test(v)) { const i = arr.findIndex((x) => typeof x === 'string' && crit(x, v)); return i; }
        return arr.findIndex((x) => x != null && typeof x === typeof v && cmp(x, v) === 0);
      }
      let best = -1;
      for (let i = 0; i < arr.length; i++) { const x = arr[i]; if (x == null || x === '' || typeof x !== typeof v) continue; const c = cmp(x, v); if (type > 0 ? c <= 0 : c >= 0) best = i; else break; }
      return best;
    };

    // financial core (Excel's sign conventions; type 0 = end of period, 1 = start)
    const fv = (r, n, p, pv, t) => (r === 0 ? -(pv + p * n) : -(pv * (1 + r) ** n + p * (1 + r * t) * ((1 + r) ** n - 1) / r));
    const pmt = (r, n, pv, f, t) => (r === 0 ? -(pv + f) / n : -(r * (pv * (1 + r) ** n + f)) / ((1 + r * t) * ((1 + r) ** n - 1)));
    const ipmt = (r, per, n, pv, f, t) => {
      if (per < 1 || per > n) throw E('#NUM!');
      const p = pmt(r, n, pv, f, t);
      if (t === 1) return per === 1 ? 0 : (fv(r, per - 2, p, pv, 1) - p) * r;
      return fv(r, per - 1, p, pv, 0) * r;
    };
    const npvAt = (r, cash) => cash.reduce((s, c, i) => s + c / (1 + r) ** (i + 1), 0);
    const solve = (f, guess) => { // Newton with a numeric derivative, then bisection fallback
      let x = guess;
      for (let i = 0; i < 100; i++) { const y = f(x); if (!Number.isFinite(y)) break; if (Math.abs(y) < 1e-10) return x; const h = Math.max(1e-7, Math.abs(x) * 1e-7); const d = (f(x + h) - y) / h; if (!d || !Number.isFinite(d)) break; const nx = x - y / d; if (Math.abs(nx - x) < 1e-12) return nx; x = nx <= -1 ? (x - 1) / 2 : nx; }
      let lo = -0.9999999, hi = 10; let flo = f(lo), fhi = f(hi);
      if (!(flo * fhi < 0)) throw E('#NUM!');
      for (let i = 0; i < 300; i++) { const m = (lo + hi) / 2, fm = f(m); if (Math.abs(fm) < 1e-10) return m; if (flo * fm < 0) { hi = m; fhi = fm; } else { lo = m; flo = fm; } }
      return (lo + hi) / 2;
    };
    const ddb = (cost, salvage, life, per, factor) => { let book = cost, dep = 0; for (let i = 1; i <= per; i++) { dep = Math.min(book * factor / life, Math.max(0, book - salvage)); book -= dep; } return dep; };

    const percentileInc = (x, k) => { if (!x.length || k < 0 || k > 1) throw E('#NUM!'); const s = sorted(x); const h = (s.length - 1) * k; const lo = Math.floor(h); return s[lo] + (h - lo) * ((s[lo + 1] ?? s[lo]) - s[lo]); };
    const percentileExc = (x, k) => { const s = sorted(x); const n = s.length; const h = (n + 1) * k - 1; if (k <= 0 || k >= 1 || h < 0 || h > n - 1) throw E('#NUM!'); const lo = Math.floor(h); return s[lo] + (h - lo) * ((s[lo + 1] ?? s[lo]) - s[lo]); };
    const truncSig = (v, sig) => { const f = 10 ** sig; return Math.floor(v * f + 1e-9) / f; };
    const percentRank = (x, v, sig, exc) => {
      const s = sorted(x); const n = s.length; if (!n) throw E('#NUM!'); if (v < s[0] || v > s[n - 1]) throw E('#N/A');
      let i = s.findIndex((y) => y >= v); let pos;
      if (s[i] === v) pos = i; else pos = i - 1 + (v - s[i - 1]) / (s[i] - s[i - 1]);
      return truncSig(exc ? (pos + 1) / (n + 1) : n === 1 ? 1 : pos / (n - 1), sig);
    };
    const rank = (v, ref, order, avg) => {
      const x = nums([ref]); if (!x.includes(v)) throw E('#N/A');
      const better = x.filter((y) => (order ? y < v : y > v)).length; const ties = x.filter((y) => y === v).length;
      return avg ? better + (ties + 1) / 2 : better + 1;
    };
    const mode = (x) => { if (!x.length) throw E('#N/A'); const cnt = new Map(); let best = null, bc = 1; for (const v of x) { const c = (cnt.get(v) || 0) + 1; cnt.set(v, c); if (c > bc) { bc = c; best = v; } } if (best === null) throw E('#N/A'); return best; };
    const pairs = (a, b) => { const x = flat(a), y = flat(b); if (x.length !== y.length) throw E('#N/A'); const px = [], py = []; x.forEach((v, i) => { if (isE(v)) throw v; if (isE(y[i])) throw y[i]; if (typeof v === 'number' && typeof y[i] === 'number') { px.push(v); py.push(y[i]); } }); return [px, py]; };
    const linReg = (ys, xs) => { const [y, x] = pairs(ys, xs); const n = x.length; if (n < 2) throw E('#DIV/0!'); const mx = mean(x), my = mean(y); let sxy = 0, sxx = 0, syy = 0; for (let i = 0; i < n; i++) { sxy += (x[i] - mx) * (y[i] - my); sxx += (x[i] - mx) ** 2; syy += (y[i] - my) ** 2; } if (!sxx) throw E('#DIV/0!'); return { n, mx, my, sxy, sxx, syy, slope: sxy / sxx }; };
    const fact = (n) => { let r = 1; for (let i = 2; i <= n; i++) r *= i; return r; };

    // SUBTOTAL / AGGREGATE share one table
    const AGG = {
      1: (x) => { if (!x.length) throw E('#DIV/0!'); return mean(x); }, 2: (x) => x.length, 4: (x) => (x.length ? Math.max(...x) : 0), 5: (x) => (x.length ? Math.min(...x) : 0),
      6: (x) => x.reduce((p, v) => p * v, 1), 7: (x) => Math.sqrt(variance(x, true)), 8: (x) => Math.sqrt(variance(x, false)), 9: sum, 10: (x) => variance(x, true), 11: (x) => variance(x, false),
      12: (x) => { if (!x.length) throw E('#NUM!'); const s = sorted(x); const m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; }, 13: mode,
    };

    const F = {
      // ---------------------------------------------------------------- statistics
      MAX: (...a) => { const x = nums(a); return x.length ? Math.max(...x) : 0; },
      MIN: (...a) => { const x = nums(a); return x.length ? Math.min(...x) : 0; },
      MAXA: (...a) => { const x = nums(a, true); return x.length ? Math.max(...x) : 0; },
      MINA: (...a) => { const x = nums(a, true); return x.length ? Math.min(...x) : 0; },
      MEDIAN: (...a) => AGG[12](nums(a)),
      MODE: (...a) => mode(nums(a)), 'MODE.SNGL': (...a) => mode(nums(a)), 'MODE.MULT': (...a) => mode(nums(a)),
      LARGE: (r, k) => { const s = sorted(nums([r])); const i = Math.ceil(num(k)); if (i < 1 || i > s.length) throw E('#NUM!'); return s[s.length - i]; },
      SMALL: (r, k) => { const s = sorted(nums([r])); const i = Math.ceil(num(k)); if (i < 1 || i > s.length) throw E('#NUM!'); return s[i - 1]; },
      COUNTA: (...a) => a.filter((x) => !omitted(x)).reduce((n, x) => n + (isArr(x) || x.isRangeRef || x.isCellRef ? flat(x).filter((v) => v != null).length : 1), 0),
      COUNTBLANK: (r) => { const v = flat(r); const full = r?.value?.full || v.length; return full - v.filter((x) => x != null && x !== '').length; },
      COUNTIFS: (...p) => { if (!p.length) throw E('#VALUE!'); const len = flat(p[0]).length; return ifsMask(p, len).filter(Boolean).length; },
      SUMIFS: (range, ...p) => sum(ifsNums(range, p)),
      AVERAGEIFS: (range, ...p) => { const x = ifsNums(range, p); if (!x.length) throw E('#DIV/0!'); return mean(x); },
      MAXIFS: (range, ...p) => { const x = ifsNums(range, p); return x.length ? Math.max(...x) : 0; },
      MINIFS: (range, ...p) => { const x = ifsNums(range, p); return x.length ? Math.min(...x) : 0; },
      STDEV: (...a) => Math.sqrt(variance(nums(a), true)), 'STDEV.S': (...a) => Math.sqrt(variance(nums(a), true)),
      STDEVP: (...a) => Math.sqrt(variance(nums(a), false)), 'STDEV.P': (...a) => Math.sqrt(variance(nums(a), false)),
      STDEVA: (...a) => Math.sqrt(variance(nums(a, true), true)), STDEVPA: (...a) => Math.sqrt(variance(nums(a, true), false)),
      VAR: (...a) => variance(nums(a), true), 'VAR.S': (...a) => variance(nums(a), true), VARP: (...a) => variance(nums(a), false), 'VAR.P': (...a) => variance(nums(a), false),
      VARA: (...a) => variance(nums(a, true), true), VARPA: (...a) => variance(nums(a, true), false),
      PERCENTILE: (r, k) => percentileInc(nums([r]), num(k)), 'PERCENTILE.INC': (r, k) => percentileInc(nums([r]), num(k)), 'PERCENTILE.EXC': (r, k) => percentileExc(nums([r]), num(k)),
      QUARTILE: (r, q) => { const k = Math.trunc(num(q)); if (k < 0 || k > 4) throw E('#NUM!'); return percentileInc(nums([r]), k / 4); },
      'QUARTILE.INC': (r, q) => F.QUARTILE(r, q),
      'QUARTILE.EXC': (r, q) => { const k = Math.trunc(num(q)); if (k < 1 || k > 3) throw E('#NUM!'); return percentileExc(nums([r]), k / 4); },
      PERCENTRANK: (r, v, s) => percentRank(nums([r]), num(v), num(s, 3), false), 'PERCENTRANK.INC': (r, v, s) => percentRank(nums([r]), num(v), num(s, 3), false), 'PERCENTRANK.EXC': (r, v, s) => percentRank(nums([r]), num(v), num(s, 3), true),
      RANK: (v, r, o) => rank(num(v), r, bool(o), false), 'RANK.EQ': (v, r, o) => rank(num(v), r, bool(o), false), 'RANK.AVG': (v, r, o) => rank(num(v), r, bool(o), true),
      TRIMMEAN: (r, p) => { const s = sorted(nums([r])); const pc = num(p); if (pc < 0 || pc >= 1 || !s.length) throw E('#NUM!'); const cut = Math.floor((s.length * pc) / 2); return mean(s.slice(cut, s.length - cut)); },
      SKEW: (...a) => { const x = nums(a); const n = x.length; if (n < 3) throw E('#DIV/0!'); const m = mean(x), sd = Math.sqrt(variance(x, true)); if (!sd) throw E('#DIV/0!'); return (n / ((n - 1) * (n - 2))) * sum(x.map((v) => ((v - m) / sd) ** 3)); },
      'SKEW.P': (...a) => { const x = nums(a); const n = x.length; const m = mean(x), sd = Math.sqrt(variance(x, false)); if (!sd) throw E('#DIV/0!'); return sum(x.map((v) => ((v - m) / sd) ** 3)) / n; },
      PEARSON: (a, b) => { const r = linReg(a, b); if (!r.syy) throw E('#DIV/0!'); return r.sxy / Math.sqrt(r.sxx * r.syy); },
      RSQ: (a, b) => { const r = linReg(a, b); if (!r.syy) throw E('#DIV/0!'); return (r.sxy * r.sxy) / (r.sxx * r.syy); },
      SLOPE: (ys, xs) => linReg(ys, xs).slope,
      STEYX: (ys, xs) => { const r = linReg(ys, xs); if (r.n < 3) throw E('#DIV/0!'); return Math.sqrt((r.syy - (r.sxy * r.sxy) / r.sxx) / (r.n - 2)); },
      TREND: (ys, xs, nx) => { const r = linReg(ys, xs); const x = omitted(nx) ? r.mx : num(nx); return r.my + r.slope * (x - r.mx); },
      PERMUT: (n, k) => { const a = Math.trunc(num(n)), b = Math.trunc(num(k)); if (a < 0 || b < 0 || b > a) throw E('#NUM!'); return fact(a) / fact(a - b); },
      PERMUTATIONA: (n, k) => { const a = Math.trunc(num(n)), b = Math.trunc(num(k)); if (a < 0 || b < 0) throw E('#NUM!'); return a ** b; },
      SUBTOTAL: (fn, ...refs) => { const f = Math.trunc(num(fn)) % 100; const g = AGG[f] || (f === 3 ? null : undefined); if (f === 3) return refs.reduce((n, r) => n + flat(r).filter((v) => v != null && v !== '').length, 0); if (!g) throw E('#VALUE!'); return g(nums(refs)); },
      AGGREGATE: (fn, opt, ...refs) => {
        const f = Math.trunc(num(fn)); const o = Math.trunc(num(opt));
        const skipErr = [2, 3, 6, 7].includes(o);
        const vals = []; for (const r of refs.slice(0, f >= 14 ? 1 : refs.length)) for (const v of flat(r)) { if (isE(v)) { if (skipErr) continue; throw v; } if (typeof v === 'number') vals.push(v); }
        if (f === 3) return refs.reduce((n, r) => n + flat(r).filter((v) => v != null && v !== '' && !(skipErr && isE(v))).length, 0);
        if (AGG[f]) return AGG[f](vals);
        const k = num(refs[1]);
        if (f === 14) return F.LARGE({ value: [vals] }, { value: k }); if (f === 15) return F.SMALL({ value: [vals] }, { value: k });
        if (f === 16) return percentileInc(vals, k); if (f === 17) return percentileInc(vals, Math.trunc(k) / 4); if (f === 18) return percentileExc(vals, k); if (f === 19) return percentileExc(vals, Math.trunc(k) / 4);
        throw E('#VALUE!');
      },

      // ---------------------------------------------------------------- lookup
      MATCH: (look, arr, type) => {
        const v = sc(look); const t = omitted(type) ? 1 : Math.sign(num(type));
        const g = grid(arr); if (g.length > 1 && g[0].length > 1) throw E('#N/A');
        const i = matchIndex(v, g.length > 1 ? g.map((r) => r[0]) : g[0], t);
        if (i < 0) throw E('#N/A'); return i + 1;
      },
      LOOKUP: (look, vec, res) => {
        const v = sc(look); const g = grid(vec);
        let keys, vals;
        if (omitted(res)) { const wide = g[0].length > g.length; keys = wide ? g[0] : g.map((r) => r[0]); vals = wide ? g[g.length - 1] : g.map((r) => r[r.length - 1]); } else { keys = flat(vec); vals = flat(res); }
        const i = matchIndex(v, keys, 1); if (i < 0) throw E('#N/A'); return vals[i] ?? E('#N/A');
      },

      // ---------------------------------------------------------------- text
      UPPER: (t) => str(t).toUpperCase(),
      SUBSTITUTE: (t, from, to, inst) => {
        const s = str(t), f = str(from), r = str(to); if (!f) return s;
        if (omitted(inst)) return s.split(f).join(r);
        const n = Math.trunc(num(inst)); if (n < 1) throw E('#VALUE!');
        let pos = -1; for (let i = 0; i < n; i++) { pos = s.indexOf(f, pos + 1); if (pos < 0) return s; }
        return s.slice(0, pos) + r + s.slice(pos + f.length);
      },
      VALUE: (t) => { const v = sc(t); if (typeof v === 'number') return v; if (typeof v === 'boolean') throw E('#VALUE!'); const p = GS.parseInput(String(v ?? '').trim()); if (typeof p.v === 'number') return p.v; throw E('#VALUE!'); },
      TEXTBEFORE: (t, d, inst) => { const s = str(t), del = str(d); const n = Math.trunc(num(inst, 1)); const parts = s.split(del); if (n > 0) { if (parts.length <= n) throw E('#N/A'); return parts.slice(0, n).join(del); } if (parts.length <= -n) throw E('#N/A'); return parts.slice(0, parts.length + n).join(del); },
      TEXTAFTER: (t, d, inst) => { const s = str(t), del = str(d); const n = Math.trunc(num(inst, 1)); const parts = s.split(del); if (n > 0) { if (parts.length <= n) throw E('#N/A'); return parts.slice(n).join(del); } if (parts.length <= -n) throw E('#N/A'); return parts.slice(parts.length + n).join(del); },
      HYPERLINK: (url, label) => (omitted(label) ? str(url) : sc(label)),
      VALUETOTEXT: (v) => str(v),
      ARRAYTOTEXT: (a) => flat(a).map((v) => (v == null ? '' : String(v))).join(', '),
      ISODD: (v) => Math.abs(Math.trunc(num(v))) % 2 === 1,

      // ---------------------------------------------------------------- financial
      PMT: (r, n, pv, f, t) => { const N = num(n); if (!N) throw E('#NUM!'); return pmt(num(r), N, num(pv), num(f), num(t) ? 1 : 0); },
      FV: (r, n, p, pv, t) => fv(num(r), num(n), num(p), num(pv), num(t) ? 1 : 0),
      PV: (r, n, p, f, t) => { const R = num(r), N = num(n), P = num(p), FV = num(f), T = num(t) ? 1 : 0; return R === 0 ? -(FV + P * N) : -(FV + P * (1 + R * T) * ((1 + R) ** N - 1) / R) / (1 + R) ** N; },
      NPER: (r, p, pv, f, t) => { const R = num(r), P = num(p), PV = num(pv), FV = num(f), T = num(t) ? 1 : 0; if (R === 0) { if (!P) throw E('#NUM!'); return -(PV + FV) / P; } const a = P * (1 + R * T) - FV * R, b = PV * R + P * (1 + R * T); if (a / b <= 0) throw E('#NUM!'); return Math.log(a / b) / Math.log(1 + R); },
      RATE: (n, p, pv, f, t, g) => { const N = num(n), P = num(p), PV = num(pv), FV = num(f), T = num(t) ? 1 : 0; return solve((r) => (Math.abs(r) < 1e-12 ? PV + P * N + FV : PV * (1 + r) ** N + P * (1 + r * T) * ((1 + r) ** N - 1) / r + FV), num(g, 0.1)); },
      IPMT: (r, per, n, pv, f, t) => ipmt(num(r), num(per), num(n), num(pv), num(f), num(t) ? 1 : 0),
      PPMT: (r, per, n, pv, f, t) => { const R = num(r), N = num(n), PV = num(pv), FV = num(f), T = num(t) ? 1 : 0; return pmt(R, N, PV, FV, T) - ipmt(R, num(per), N, PV, FV, T); },
      CUMIPMT: (r, n, pv, s, e, t) => { const R = num(r), N = num(n), PV = num(pv), S = Math.trunc(num(s)), En = Math.trunc(num(e)), T = num(t) ? 1 : 0; if (R <= 0 || N <= 0 || PV <= 0 || S < 1 || En < S || En > N) throw E('#NUM!'); let x = 0; for (let i = S; i <= En; i++) x += ipmt(R, i, N, PV, 0, T); return x; },
      CUMPRINC: (r, n, pv, s, e, t) => { const R = num(r), N = num(n), PV = num(pv), S = Math.trunc(num(s)), En = Math.trunc(num(e)), T = num(t) ? 1 : 0; if (R <= 0 || N <= 0 || PV <= 0 || S < 1 || En < S || En > N) throw E('#NUM!'); const p = pmt(R, N, PV, 0, T); let x = 0; for (let i = S; i <= En; i++) x += p - ipmt(R, i, N, PV, 0, T); return x; },
      ISPMT: (r, per, n, pv) => { const R = num(r), P = num(per), N = num(n), PV = num(pv); return -PV * R * (1 - P / N); },
      NPV: (r, ...cash) => npvAt(num(r), nums(cash)),
      IRR: (vals, g) => { const c = nums([vals]); if (!c.some((v) => v > 0) || !c.some((v) => v < 0)) throw E('#NUM!'); return solve((r) => c.reduce((s, v, i) => s + v / (1 + r) ** i, 0), num(g, 0.1)); },
      XNPV: (r, vals, dates) => { const R = num(r), c = nums([vals]), d = nums([dates]); if (c.length !== d.length) throw E('#NUM!'); return c.reduce((s, v, i) => s + v / (1 + R) ** ((d[i] - d[0]) / 365), 0); },
      XIRR: (vals, dates, g) => { const c = nums([vals]), d = nums([dates]); if (c.length !== d.length || !c.some((v) => v > 0) || !c.some((v) => v < 0)) throw E('#NUM!'); return solve((r) => c.reduce((s, v, i) => s + v / (1 + r) ** ((d[i] - d[0]) / 365), 0), num(g, 0.1)); },
      MIRR: (vals, fr, rr) => { const c = nums([vals]); const f = num(fr), rv = num(rr); const n = c.length; const pos = c.reduce((s, v, i) => s + (v > 0 ? v * (1 + rv) ** (n - 1 - i) : 0), 0); const neg = c.reduce((s, v, i) => s + (v < 0 ? v / (1 + f) ** i : 0), 0); if (!pos || !neg) throw E('#DIV/0!'); return (-pos / neg) ** (1 / (n - 1)) - 1; },
      SLN: (c, s, l) => { const L = num(l); if (!L) throw E('#DIV/0!'); return (num(c) - num(s)) / L; },
      SYD: (c, s, l, p) => { const L = num(l), P = num(p); if (L <= 0 || P < 1 || P > L) throw E('#NUM!'); return ((num(c) - num(s)) * (L - P + 1) * 2) / (L * (L + 1)); },
      DDB: (c, s, l, p, f) => { const L = num(l), P = num(p); if (L <= 0 || P < 1 || P > L) throw E('#NUM!'); return ddb(num(c), num(s), L, P, num(f, 2)); },
      DB: (c, s, l, p, m) => {
        const C = num(c), S = num(s), L = num(l), P = num(p), M = num(m, 12); if (C < 0 || L <= 0 || P < 1 || P > L + 1 || M < 1 || M > 12) throw E('#NUM!');
        const rate = Math.round((1 - (S / C) ** (1 / L)) * 1000) / 1000; let total = 0, dep = 0;
        for (let i = 1; i <= P; i++) { if (i === 1) dep = (C * rate * M) / 12; else if (i === L + 1) dep = ((C - total) * rate * (12 - M)) / 12; else dep = (C - total) * rate; total += dep; }
        return dep;
      },
      VDB: (c, s, l, st, en, f, noSwitch) => {
        const C = num(c), S = num(s), L = num(l), a = num(st), b = num(en), fac = num(f, 2), ns = bool(noSwitch);
        if (a < 0 || b < a || b > L) throw E('#NUM!');
        let book = C, out = 0;
        for (let i = 0; i < Math.ceil(b); i++) {
          const ddbDep = Math.min(book * fac / L, Math.max(0, book - S)); const slnDep = (book - S) / (L - i);
          const dep = !ns && slnDep > ddbDep ? slnDep : ddbDep;
          const lo = Math.max(a, i), hi = Math.min(b, i + 1); if (hi > lo) out += dep * (hi - lo);
          book -= dep;
        }
        return out;
      },
      EFFECT: (r, n) => { const R = num(r), N = Math.trunc(num(n)); if (R <= 0 || N < 1) throw E('#NUM!'); return (1 + R / N) ** N - 1; },
      NOMINAL: (r, n) => { const R = num(r), N = Math.trunc(num(n)); if (R <= 0 || N < 1) throw E('#NUM!'); return N * ((1 + R) ** (1 / N) - 1); },
      PDURATION: (r, pv, f) => { const R = num(r), PV = num(pv), FV = num(f); if (R <= 0 || PV <= 0 || FV <= 0) throw E('#NUM!'); return (Math.log(FV) - Math.log(PV)) / Math.log(1 + R); },
      RRI: (n, pv, f) => { const N = num(n), PV = num(pv), FV = num(f); if (N <= 0 || !PV) throw E('#NUM!'); return (FV / PV) ** (1 / N) - 1; },
      FVSCHEDULE: (p, sched) => nums([sched]).reduce((v, r) => v * (1 + r), num(p)),
    };
    return F;
  };
})(window.GS);
