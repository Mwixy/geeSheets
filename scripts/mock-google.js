// A small stand-in for Google's OAuth, Drive and Sheets APIs, used by `npm run test:google`.
// It keeps spreadsheets in memory, applies batchUpdate requests like Google does, and logs every request.
const http = require('http');

function makeState() {
  const cell = (v, extra = {}) => ({ userEnteredValue: typeof v === 'number' ? { numberValue: v } : typeof v === 'boolean' ? { boolValue: v } : String(v).startsWith('=') ? { formulaValue: v } : { stringValue: v }, ...extra });
  const stageDv = { condition: { type: 'ONE_OF_LIST', values: ['Recruitment In Progress', 'Selection / Interview Stage', 'Completed', 'STUCK'].map((x) => ({ userEnteredValue: x })) }, strict: true, showCustomUi: true };
  const hdr = (t) => cell(t, { userEnteredFormat: { backgroundColorStyle: { rgbColor: { red: 1, green: 0.95, blue: 0.8 } }, textFormat: { bold: true, fontSize: 12 } } });
  const grid = new Map();
  const set = (r, c, v) => grid.set(`${r}:${c}`, v);
  ['SL', 'Country', 'Company', 'Qty', 'Current Stage', 'Done', 'Total'].forEach((h, c) => set(0, c, hdr(h)));
  [[1, 'MONGOLIA', 'Pastry Corp Mongolia', 1, 'Recruitment In Progress', false], [2, 'MONGOLIA', 'Seven Nuga Resort', 2, 'STUCK', false], [3, 'MONGOLIA', 'NAR-URT LLC', 13, 'Selection / Interview Stage', true]].forEach((row, i) => {
    const r = i + 1;
    row.forEach((v, c) => set(r, c, c === 4 ? cell(v, { dataValidation: stageDv }) : c === 5 ? cell(v, { dataValidation: { condition: { type: 'BOOLEAN' } } }) : cell(v)));
  });
  set(1, 6, { ...cell('=SUM(D2:D4)'), effectiveValue: { numberValue: 16 } });
  set(2, 6, { ...cell('=GOOGLEFINANCE("GOOG")'), effectiveValue: { numberValue: 123 } }); // Google-only function
  return {
    version: 10,
    log: [],
    files: {
      sheet1: { id: 'sheet1', name: 'EGE-MINI ASSISTANT', mimeType: 'application/vnd.google-apps.spreadsheet', owners: [{ displayName: 'Me', me: true }], canEdit: true, version: 10 },
      shared1: { id: 'shared1', name: 'Shared Budget', mimeType: 'application/vnd.google-apps.spreadsheet', owners: [{ displayName: 'Ayşe Demir', me: false }], canEdit: false, version: 3, shared: true },
    },
    books: {
      sheet1: { title: 'EGE-MINI ASSISTANT', sheets: [{ properties: { sheetId: 0, title: 'Sheet1', index: 0, gridProperties: { rowCount: 1000, columnCount: 26, frozenRowCount: 1 } }, grid, merges: [{ sheetId: 0, startRowIndex: 5, endRowIndex: 6, startColumnIndex: 0, endColumnIndex: 3 }], rowMeta: {}, colMeta: { 2: { pixelSize: 180 } } }] },
      shared1: { title: 'Shared Budget', sheets: [{ properties: { sheetId: 0, title: 'Budget', index: 0, gridProperties: { rowCount: 100, columnCount: 10 } }, grid: new Map([['0:0', cell('Income')], ['0:1', cell(4300)]]), merges: [], rowMeta: {}, colMeta: {} }] },
    },
  };
}

function serve(port = 0) {
  const S = makeState();
  const json = (res, code, obj) => { res.writeHead(code, { 'Content-Type': 'application/json' }); res.end(JSON.stringify(obj)); };
  const sheetJson = (id) => {
    const b = S.books[id];
    return {
      spreadsheetId: id, spreadsheetUrl: `https://docs.google.com/spreadsheets/d/${id}/edit`, properties: { title: b.title, locale: 'en_US' },
      sheets: b.sheets.map((sh) => {
        let maxR = 0, maxC = 0; for (const k of sh.grid.keys()) { const [r, c] = k.split(':').map(Number); maxR = Math.max(maxR, r); maxC = Math.max(maxC, c); }
        const rowData = []; for (let r = 0; r <= maxR; r++) { const values = []; for (let c = 0; c <= maxC; c++) { const v = sh.grid.get(`${r}:${c}`); values.push(v ? { ...v, effectiveValue: v.effectiveValue || (v.userEnteredValue?.formulaValue ? undefined : v.userEnteredValue) } : {}); } rowData.push({ values }); }
        return { properties: sh.properties, merges: sh.merges, data: [{ startRow: 0, startColumn: 0, rowData, rowMetadata: Array.from({ length: maxR + 1 }, (_, i) => sh.rowMeta[i] || {}), columnMetadata: Array.from({ length: maxC + 1 }, (_, i) => sh.colMeta[i] || {}) }] };
      }),
    };
  };
  const shift = (sh, dim, at, n) => { const g = new Map(); for (const [k, v] of sh.grid) { let [r, c] = k.split(':').map(Number); const i = dim === 'ROWS' ? r : c; if (n < 0 && i >= at && i < at - n) continue; if (i >= at) { if (dim === 'ROWS') r += n; else c += n; } g.set(`${r}:${c}`, v); } sh.grid = g; };
  function apply(id, req) {
    const b = S.books[id]; const find = (gid) => b.sheets.find((s) => s.properties.sheetId === gid);
    const [type] = Object.keys(req); const q = req[type];
    switch (type) {
      case 'updateCells': { const sh = find(q.start.sheetId); const fields = q.fields.split(','); q.rows.forEach((row, i) => row.values.forEach((v, j) => { const k = `${q.start.rowIndex + i}:${q.start.columnIndex + j}`; const cur = { ...(sh.grid.get(k) || {}) }; for (const f of fields) { if (v[f] === undefined || (f === 'userEnteredValue' && !Object.keys(v[f]).length)) delete cur[f]; else cur[f] = v[f]; } if (fields.includes('userEnteredValue')) delete cur.effectiveValue; if (Object.keys(cur).length) sh.grid.set(k, cur); else sh.grid.delete(k); })); return {}; }
      case 'insertDimension': shift(find(q.range.sheetId), q.range.dimension, q.range.startIndex, q.range.endIndex - q.range.startIndex); return {};
      case 'deleteDimension': shift(find(q.range.sheetId), q.range.dimension, q.range.startIndex, -(q.range.endIndex - q.range.startIndex)); return {};
      case 'updateSheetProperties': { const sh = find(q.properties.sheetId); for (const f of q.fields.split(',')) { const path = f.split('.'); let src = q.properties, dst = sh.properties; for (let i = 0; i < path.length - 1; i++) { src = src[path[i]] || {}; dst = dst[path[i]] = dst[path[i]] || {}; } dst[path[path.length - 1]] = src[path[path.length - 1]]; } return {}; }
      case 'mergeCells': find(q.range.sheetId).merges.push(q.range); return {};
      case 'unmergeCells': { const sh = find(q.range.sheetId); sh.merges = sh.merges.filter((m) => !(m.startRowIndex === q.range.startRowIndex && m.startColumnIndex === q.range.startColumnIndex)); return {}; }
      case 'addSheet': { const gid = 1000 + b.sheets.length; b.sheets.push({ properties: { sheetId: gid, title: q.properties.title, index: q.properties.index, gridProperties: { rowCount: 1000, columnCount: 26 } }, grid: new Map(), merges: [], rowMeta: {}, colMeta: {} }); return { addSheet: { properties: { sheetId: gid, title: q.properties.title } } }; }
      case 'updateDimensionProperties': { const sh = find(q.range.sheetId); for (let i = q.range.startIndex; i < q.range.endIndex; i++) { const meta = q.range.dimension === 'ROWS' ? sh.rowMeta : sh.colMeta; meta[i] = { ...(meta[i] || {}), ...q.properties }; } return {}; }
      default: return {};
    }
  }
  const server = http.createServer((req, res) => {
    let body = ''; req.on('data', (d) => { body += d; });
    req.on('end', () => {
      const u = new URL(req.url, 'http://x'); const p = u.pathname;
      const entry = { method: req.method, path: p, auth: req.headers.authorization || '', body: body ? (() => { try { return JSON.parse(body); } catch { return body.length; } })() : null };
      if (!p.startsWith('/__')) S.log.push(entry);
      if (p === '/o/oauth2/v2/auth') { const redir = `${u.searchParams.get('redirect_uri')}?code=testcode&state=${u.searchParams.get('state')}`; res.writeHead(302, { Location: redir }); res.end(); return; }
      if (p === '/token') { const form = new URLSearchParams(body); if (form.get('grant_type') === 'authorization_code' && (form.get('code') !== 'testcode' || !form.get('code_verifier'))) return json(res, 400, { error: 'invalid_grant' }); return json(res, 200, { access_token: 'access-123', refresh_token: 'refresh-456', expires_in: 3600 }); }
      if (p === '/v1/userinfo') return json(res, 200, { name: 'Test User', email: 'test.user@example.com', picture: '' });
      if (p === '/revoke') return json(res, 200, {});
      if (p !== '/__state' && p !== '/__remoteEdit' && entry.auth !== 'Bearer access-123') return json(res, 401, { error: { message: 'Unauthorized' } });
      if (p === '/__state') { const out = {}; for (const [id, b] of Object.entries(S.books)) out[id] = { title: b.title, sheets: b.sheets.map((s) => ({ properties: s.properties, merges: s.merges, cells: Object.fromEntries(s.grid), colMeta: s.colMeta })) }; return json(res, 200, { books: out, log: S.log, version: S.files.sheet1.version }); }
      if (p === '/__remoteEdit') { const sh = S.books.sheet1.sheets[0]; sh.grid.set('1:2', { userEnteredValue: { stringValue: 'Edited by Ayşe' } }); S.files.sheet1.version += 1; return json(res, 200, { ok: true }); }
      if (p === '/drive/v3/files' && req.method === 'GET') {
        const q = u.searchParams.get('q') || ''; let files = Object.values(S.files);
        if (q.includes('sharedWithMe')) files = files.filter((f) => f.shared); if (q.includes("'me' in owners")) files = files.filter((f) => f.owners[0].me);
        return json(res, 200, { files: files.map((f) => ({ id: f.id, name: f.name, mimeType: f.mimeType, modifiedTime: new Date().toISOString(), owners: f.owners, capabilities: { canEdit: f.canEdit } })) });
      }
      let m = /^\/drive\/v3\/files\/([^/]+)$/.exec(p);
      if (m && S.files[m[1]]) { const f = S.files[m[1]]; return json(res, 200, { id: f.id, name: f.name, version: String(f.version), modifiedTime: new Date().toISOString(), lastModifyingUser: { displayName: 'Ayşe Demir', me: false }, capabilities: { canEdit: f.canEdit }, webViewLink: '' }); }
      m = /^\/v4\/spreadsheets\/([^/:]+)$/.exec(p);
      if (m && req.method === 'GET' && S.books[m[1]]) return json(res, 200, sheetJson(m[1]));
      m = /^\/v4\/spreadsheets\/([^/:]+):batchUpdate$/.exec(p);
      if (m && req.method === 'POST') {
        const f = S.files[m[1]]; if (!f?.canEdit) return json(res, 403, { error: { message: 'The caller does not have permission' } });
        const replies = JSON.parse(body).requests.map((r) => apply(m[1], r)); f.version += 1; return json(res, 200, { spreadsheetId: m[1], replies });
      }
      json(res, 404, { error: { message: `mock: no route for ${req.method} ${p}` } });
    });
  });
  return new Promise((resolve) => server.listen(port, '127.0.0.1', () => resolve({ server, port: server.address().port, state: S })));
}
module.exports = { serve };
