// Engine tests: node scripts/test-engine.js
const assert = require('assert');
const path = require('path');
global.window = global; global.navigator = { language: 'en-US' };
global.localStorage = { getItem: () => null, setItem() {} };
global.XLSX = require('xlsx');
const R = (f) => require(path.join(__dirname, '..', 'src', 'renderer', f));
R('vendor/formula.js'); global.GS = {}; global.GS.toast = (m) => { global.lastToast = m; };
R('js/model.js'); R('js/functions.js'); R('js/calc.js'); R('js/templates.js'); global.GS.setLocale('en-US'); // Node's own navigator reports the OS locale
const GS = global.GS;
let pass = 0; const t = (name, fn) => { fn(); pass++; };

GS.wb = GS.newWorkbook(); const sh = GS.sheet();
const put = (a, raw, s = sh) => { const p = GS.parseAddr(a); const inp = String(raw).startsWith('=') ? { f: String(raw).slice(1), v: null } : GS.parseInput(raw); GS.tx('t', () => GS.setCell(s, p.r, p.c, inp.f ? { f: inp.f, v: null } : { v: inp.v, ...(inp.fmt ? { s: { numFmt: inp.fmt } } : {}) })); GS.calc.changed([{ sh: s, r: p.r, c: p.c }]); };
const val = (a, s = sh) => { const p = GS.parseAddr(a); return GS.getCell(s, p.r, p.c)?.v; };

t('addresses', () => { assert.equal(GS.colName(0), 'A'); assert.equal(GS.colName(25), 'Z'); assert.equal(GS.colName(26), 'AA'); assert.equal(GS.colName(16383), 'XFD'); assert.equal(GS.colIndex('AA'), 26); assert.deepEqual(GS.parseRange('B2:A1'), { r1: 0, c1: 0, r2: 1, c2: 1 }); });
t('input parsing', () => {
  assert.deepEqual(GS.parseInput('12%'), { v: 0.12, fmt: '0%' }); assert.equal(GS.parseInput('1,200.5').v, 1200.5); assert.equal(GS.parseInput("'007").v, '007');
  assert.equal(GS.parseInput('TRUE').v, true); assert.equal(GS.parseInput('₺4.300,00').v, '₺4.300,00'); assert.equal(GS.parseInput('$1,200').v, 1200);
  assert.equal(GS.parseInput('30.03.2026').v, GS.ymdToSerial(2026, 3, 30)); assert.equal(GS.parseInput('2026-03-30').v, 46111); assert.equal(GS.parseInput('#N/A').v.e, '#N/A');
});
t('formatting', () => { assert.equal(GS.formatValue(46111, 'dd.mm.yyyy'), '30.03.2026'); assert.equal(GS.formatValue(0.125, '0.0%'), '12.5%'); assert.equal(GS.formatValue(1234.5, '#,##0.00'), '1,234.50'); assert.equal(GS.formatValue(1 / 3), '0.333333333'); assert.equal(GS.formatValue(true), 'TRUE'); });
t('turkish locale', () => { GS.setLocale('tr-TR'); assert.equal(GS.locale.decimal, ','); assert.equal(GS.locale.dateFmt, 'd.mm.yyyy'); assert.equal(GS.formatValue(1, GS.locale.dateFmt), '1.01.1900'); assert.equal(GS.parseInput('3,5').v, 3.5); assert.equal(GS.parseInput('1.200,50').v, 1200.5); assert.equal(GS.parseInput('%12,5').v, 0.125); assert.equal(GS.parseInput('₺4.300,00').v, 4300); assert.equal(GS.parseInput('30.03.2026').v, 46111); assert.equal(GS.formatValue(1234.5, '#,##0.00'), '1.234,50'); assert.equal(GS.formatValue(3.5), '3,5'); assert.equal(GS.formatValue(46111, 'dd/mm/yyyy'), '30.03.2026'); assert.equal(GS.numberToEdit(0.1 + 0.2), '0,3'); GS.setLocale('en-US'); assert.equal(GS.parseInput('3,5').v, '3,5'); assert.equal(GS.formatValue(3.5), '3.5'); });
t('formulas + chain recalc', () => {
  put('A1', 5); put('A2', 7); put('A3', '=SUM(A1:A2)'); put('A4', '=A3*2'); assert.equal(val('A3'), 12); assert.equal(val('A4'), 24);
  put('A1', 10); assert.equal(val('A3'), 17); assert.equal(val('A4'), 34);
  put('B1', '=IF(A1>5,"big","small")'); assert.equal(val('B1'), 'big');
  put('B2', '=A1/0'); assert.equal(val('B2').e, '#DIV/0!');
  put('B3', '=VLOOKUP(7,A1:A4,1,FALSE)'); assert.equal(val('B3'), 7);
  put('B4', '=TEXTJOIN("-",TRUE,A1:A2)'); assert.equal(val('B4'), '10-7');
  put('B5', '=IFS(A1>100,"x",A1>5,"y")'); assert.equal(val('B5'), 'y');
  put('B6', '=XLOOKUP(7,A1:A2,B1:B2)'); assert.ok(GS.isErr(val('B6')));
  put('B7', '=COUNTIF(A1:A4,">8")'); assert.equal(val('B7'), 3);
});
t('cross-sheet + rename-safe refs', () => {
  GS.wb.sheets.push(GS.newSheet('Data Sheet')); const s2 = GS.wb.sheets[1];
  put('A1', 100, s2); put('C1', "='Data Sheet'!A1+A1"); assert.equal(val('C1'), 110);
  put('A1', 50, s2); assert.equal(val('C1'), 60);
});
t('circular reference', () => { put('D1', '=D2+1'); put('D2', '=D1+1'); assert.ok(GS.isErr(val('D2')) || GS.isErr(val('D1'))); });
t('undo/redo', () => { put('E1', 1); put('E1', 2); GS.undo(); assert.equal(val('E1'), 1); GS.redo(); assert.equal(val('E1'), 2); });
t('shift + adjust formulas', () => {
  assert.equal(GS.shiftFormula('SUM(A1:B2)+$C$3+"A1"', 2, 1), 'SUM(B3:C4)+$C$3+"A1"');
  assert.equal(GS.shiftFormula('A1', -1, 0), '#REF!');
  assert.equal(GS.adjustRefs('A5+Sheet2!A5', 'Sheet1', 'Sheet1', 'r', 2, 3), 'A8+Sheet2!A5');
  assert.equal(GS.adjustRefs('B2', 'Sheet1', 'Sheet1', 'c', 1, -1), '#REF!');
});
t('axis', () => { const a = new GS.Axis(20); a.set(2, 50); a.hide(4, true); assert.equal(a.pos(3), 90); assert.equal(a.pos(5), 110); assert.equal(a.indexAt(45), 2); assert.equal(a.indexAt(91), 3); assert.equal(a.indexAt(115), 5); a.shift(1, 2); assert.equal(a.size(4), 50); });
t('google fallback', () => { const p = GS.parseAddr('F1'); GS.tx('t', () => GS.setCell(sh, p.r, p.c, { f: 'QUERY(A1:B3,"select A")', v: null })); GS.getCell(sh, p.r, p.c).ev = 'remote'; GS.calc.changed([{ sh, r: p.r, c: p.c }]); assert.equal(val('F1'), 'remote'); });
t('functions match Excel', () => {
  const X = require('./excel-functions.json'); GS.wb = GS.newWorkbook(); const s = GS.sheet(); s.name = 'Sheet1';
  Object.entries(X.data).forEach(([col, vals]) => vals.forEach((v, i) => GS.setCell(s, i, GS.colIndex(col), { v })));
  const bad = X.cases.filter(([f, want]) => { let v = GS.calc.evalFormula(f, s, 20, 10); if (GS.isErr(v)) v = v.e; return typeof want === 'number' ? !(typeof v === 'number' && Math.abs(v - want) <= 1e-7 * Math.max(1, Math.abs(want))) : String(v) !== String(want); });
  assert.deepEqual(bad, [], `differs from Excel: ${JSON.stringify(bad)}`);
});
t('template formulas have no errors', () => {
  for (const tpl of GS.TEMPLATES || []) { const wb = tpl.build(); GS.wb = wb; GS.calc.rebuild(); GS.calc.recalcAll(); for (const sh of wb.sheets) for (const [k, c] of sh.cells) if (c.f != null && GS.isErr(c.v)) assert.fail(`${tpl.name} ${sh.name}!${k} =${c.f} -> ${c.v.e}`); }
});
console.log(`ENGINE TESTS PASSED: ${pass}; functions available: ${GS.calc.functionNames().length}`);
