// Google sync end-to-end test: node scripts/test-google.js
// Starts the mock Google API, runs geeSheets against it, then checks what actually reached the "server".
const { spawn } = require('child_process');
const path = require('path');
const { serve } = require('./mock-google');

(async () => {
  const { server, port } = await serve();
  const base = `http://127.0.0.1:${port}`;
  const electron = process.env.GEESHEETS_BIN || require('electron'); // path to the binary (or a packaged geeSheets.exe)
  const child = spawn(electron, [...(process.env.GEESHEETS_BIN ? [] : [path.join(__dirname, '..')]), ...(process.getuid?.() === 0 ? ['--no-sandbox'] : []), '--selftest', 'google'], { env: { ...process.env, GEESHEETS_GOOGLE_MOCK: base }, stdio: ['ignore', 'pipe', 'pipe'] });
  let outText = ''; child.stdout.on('data', (d) => { outText += d; }); child.stderr.on('data', () => {});
  const timer = setTimeout(() => child.kill(), 120000);
  await new Promise((r) => child.on('exit', r)); clearTimeout(timer);
  const line = outText.split(/\r?\n/).find((l) => l.startsWith('GTEST'));
  if (!line) { console.log(outText); throw new Error('geeSheets did not report a result'); }
  if (line.startsWith('GTEST FAIL')) throw new Error(line);
  const res = JSON.parse(line.slice(6));
  console.log('APP STEPS');
  res.steps.forEach((s) => console.log(`  ${s.ok ? 'ok  ' : 'FAIL'} ${s.n}${s.info !== undefined ? `  ${JSON.stringify(s.info)}` : ''}`));

  const state = await (await fetch(`${base}/__state`)).json();
  const sh = state.books.sheet1.sheets[0]; const cells = sh.cells;
  const val = (k) => { const v = cells[k]?.userEnteredValue; return v ? Object.values(v)[0] : undefined; };
  const checks = [
    ['sheet renamed on Google', sh.properties.title === 'Tracker'],
    ['typed text saved (B2)', val('1:1') === 'TURKEY'],
    ['checkbox ticked (F2)', val('1:5') === true],
    ['formula saved and moved by the inserted row (G6)', String(val('5:6')).startsWith('=SUM(D2:D4)*2')],
    ['row inserted (Seven Nuga moved to row 4)', val('3:2') === 'Seven Nuga Resort'],
    ['italic added, bold kept (A1)', cells['0:0']?.userEnteredFormat?.textFormat?.italic === true && cells['0:0']?.userEnteredFormat?.textFormat?.bold === true],
    ['column width saved (B = 150px)', sh.colMeta['1']?.pixelSize === 150],
    ['new sheet created with its text', state.books.sheet1.sheets.some((x) => x.properties.title === 'Notes' && Object.values(x.cells)[0]?.userEnteredValue?.stringValue === 'new sheet text')],
    ['every API call carried the access token', state.log.filter((e) => !['/o/oauth2/v2/auth', '/token', '/revoke'].includes(e.path)).every((e) => e.auth === 'Bearer access-123')],
    ['nothing was written to the view-only file', !state.log.some((e) => e.path.includes('shared1:batchUpdate'))],
    ['PKCE sign-in accepted (mock rejects a token exchange without code_verifier)', res.steps[0].ok && state.log.some((e) => e.path === '/token')],
  ];
  console.log('SERVER STATE');
  checks.forEach(([n, ok]) => console.log(`  ${ok ? 'ok  ' : 'FAIL'} ${n}`));
  const batches = state.log.filter((e) => e.path.endsWith(':batchUpdate'));
  console.log(`  (${batches.length} batchUpdate calls with ${batches.reduce((a, b) => a + (b.body?.requests?.length || 0), 0)} requests)`);
  server.close();
  const allOk = res.ok && checks.every((c) => c[1]);
  console.log(allOk ? 'GOOGLE SYNC TEST PASSED' : 'GOOGLE SYNC TEST FAILED');
  process.exit(allOk ? 0 : 1);
})().catch((e) => { console.error(e); process.exit(1); });
