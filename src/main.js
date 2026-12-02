'use strict';
const { app, BrowserWindow, ipcMain, dialog, shell, Menu, screen, nativeTheme } = require('electron');
const path = require('path');
const fs = require('fs');
const google = require('./google');

app.setName('geeSheets');
if (process.argv.includes('--selftest')) app.setPath('userData', path.join(app.getPath('temp'), 'geesheets-selftest')); // never touch the real settings
const RECENT = () => path.join(app.getPath('userData'), 'recent.json');
const iconPath = () => path.join(__dirname, '..', 'build', 'icons', '512x512.png');
const SHEET_EXT = /\.(xlsx|xlsm|xls|csv|tsv|ods|txt)$/i;

function readRecent() { try { return JSON.parse(fs.readFileSync(RECENT(), 'utf8')); } catch { return []; } }
function writeRecent(list) { fs.mkdirSync(path.dirname(RECENT()), { recursive: true }); fs.writeFileSync(RECENT(), JSON.stringify(list.slice(0, 40), null, 1)); }
function addRecent(file) {
  const list = readRecent().filter((r) => r.path !== file);
  list.unshift({ path: file, name: path.basename(file), dir: path.dirname(file), time: Date.now() });
  writeRecent(list);
}

const args = process.argv.slice(app.isPackaged ? 1 : 2);
const selftest = args.includes('--selftest') ? args.slice(args.indexOf('--selftest') + 1) : null;
const fileArg = () => args.find((a) => SHEET_EXT.test(a) && fs.existsSync(a));

const windows = new Set();
function createWindow(openPath) {
  const { width, height } = screen.getPrimaryDisplay().workAreaSize;
  const win = new BrowserWindow({
    width: Math.min(1600, width), height: Math.min(1000, height), minWidth: 900, minHeight: 560,
    title: 'geeSheets', icon: iconPath(), backgroundColor: '#f3f3f3', show: !selftest, frame: false, autoHideMenuBar: true,
    ...(selftest ? { x: -5000, y: 0, width: 1600, height: 1000, skipTaskbar: true } : {}),
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, nodeIntegration: false, sandbox: true, spellcheck: true, backgroundThrottling: !selftest },
  });
  if (selftest && selftest[2]) win.showInactive(); // hidden windows stop painting, so screenshot runs use an off-screen window
  windows.add(win);
  win.on('closed', () => windows.delete(win));
  if (selftest) win.webContents.on('console-message', (_e, level, msg, line, src) => { if (level >= 2) console.log(`[renderer ${level === 3 ? 'error' : 'warn'}] ${msg} (${String(src).split('/').pop()}:${line})`); });
  win.loadFile(path.join(__dirname, 'renderer', 'index.html'));
  win.webContents.on('did-finish-load', () => {
    if (openPath) openInWindow(win, openPath);
    if (selftest) runSelftest(win);
  });
  win.webContents.setWindowOpenHandler(({ url }) => { if (/^https?:|^mailto:/i.test(url)) shell.openExternal(url); return { action: 'deny' }; });
  win.webContents.on('will-navigate', (e, url) => { if (!url.startsWith('file://')) { e.preventDefault(); shell.openExternal(url); } });
  win.on('close', (e) => { if (win._forceClose || selftest) return; e.preventDefault(); win.webContents.send('app:requestClose'); });
  win.on('maximize', () => win.webContents.send('win:max', true));
  win.on('unmaximize', () => win.webContents.send('win:max', false));
  win.on('focus', () => win.webContents.send('win:focus'));
  win.webContents.on('context-menu', (_e, p) => {
    if (!p.isEditable) return;
    const items = p.dictionarySuggestions.slice(0, 5).map((s) => ({ label: s, click: () => win.webContents.replaceMisspelling(s) }));
    if (items.length) items.push({ type: 'separator' });
    items.push({ role: 'cut' }, { role: 'copy' }, { role: 'paste' }, { role: 'selectAll' });
    Menu.buildFromTemplate(items).popup();
  });
  return win;
}

const fileMsg = (file) => { const d = fs.readFileSync(file); return { path: file, name: path.basename(file), data: d.buffer.slice(d.byteOffset, d.byteOffset + d.byteLength) }; };
function openInWindow(win, file) {
  try { addRecent(file); win.webContents.send('file:opened', fileMsg(file)); } catch (e) { dialog.showErrorBox('geeSheets', `Couldn't open ${file}\n${e.message}`); }
}

// Self-test: import a workbook, export .xlsx again and render PNGs (used for verification).
async function runSelftest(win) {
  const [input, output, pngDir] = selftest;
  if (input === 'google') { // Google sync test against a mock API (GEESHEETS_GOOGLE_MOCK)
    try { const res = await win.webContents.executeJavaScript('GS.gtest()'); console.log('GTEST', JSON.stringify(res)); } catch (e) { console.log('GTEST FAIL', e.message); }
    app.exit(0); return;
  }
  try {
    const b64 = input ? fs.readFileSync(input).toString('base64') : '';
    const res = await win.webContents.executeJavaScript(`GS.selftest(${JSON.stringify(b64)}, ${JSON.stringify(input ? path.basename(input) : '')}, ${JSON.stringify(!!pngDir)})`);
    if (output && res.xlsx) fs.writeFileSync(output, Buffer.from(res.xlsx, 'base64'));
    if (pngDir) { fs.mkdirSync(pngDir, { recursive: true }); (res.pngs || []).forEach((p, i) => fs.writeFileSync(path.join(pngDir, `shot${i + 1}.png`), Buffer.from(p, 'base64'))); }
    console.log('SELFTEST OK', JSON.stringify(res.report));
  } catch (e) { console.log('SELFTEST FAIL', e.message); }
  app.exit(0);
}

const W = (e) => BrowserWindow.fromWebContents(e.sender);
const FILTERS = [
  { name: 'All Excel Files', extensions: ['xlsx', 'xlsm', 'xls', 'csv', 'ods'] },
  { name: 'Excel Workbook', extensions: ['xlsx', 'xlsm'] }, { name: 'Excel 97-2003 Workbook', extensions: ['xls'] },
  { name: 'CSV / Text', extensions: ['csv', 'tsv', 'txt'] }, { name: 'OpenDocument Spreadsheet', extensions: ['ods'] }, { name: 'All Files', extensions: ['*'] },
];
const SAVE_FILTERS = { xlsx: { name: 'Excel Workbook', extensions: ['xlsx'] }, csv: { name: 'CSV (Comma delimited)', extensions: ['csv'] }, ods: { name: 'OpenDocument Spreadsheet', extensions: ['ods'] }, xls: { name: 'Excel 97-2003 Workbook', extensions: ['xls'] }, pdf: { name: 'PDF', extensions: ['pdf'] }, html: { name: 'Web Page', extensions: ['html'] }, tsv: { name: 'Text (Tab delimited)', extensions: ['txt', 'tsv'] } };

ipcMain.handle('file:openDialog', async (e) => {
  const r = await dialog.showOpenDialog(W(e), { title: 'Open', filters: FILTERS, properties: ['openFile'] });
  if (r.canceled || !r.filePaths[0]) return null;
  addRecent(r.filePaths[0]);
  return fileMsg(r.filePaths[0]);
});
ipcMain.handle('file:read', (_e, file) => { addRecent(file); return fileMsg(file); });
ipcMain.handle('file:save', async (e, { path: file, data, saveAs, name, ext = 'xlsx' }) => {
  let target = file;
  if (!target || saveAs) {
    const r = await dialog.showSaveDialog(W(e), { title: saveAs ? 'Save As' : 'Save', defaultPath: target || path.join(app.getPath('documents'), `${name || 'Book1'}.${ext}`), filters: [SAVE_FILTERS[ext] || SAVE_FILTERS.xlsx] });
    if (r.canceled || !r.filePath) return null;
    target = r.filePath;
  }
  fs.writeFileSync(target, Buffer.from(data));
  if (/\.(xlsx|xls|csv|ods|tsv|txt)$/i.test(target)) addRecent(target);
  return { path: target, name: path.basename(target) };
});
ipcMain.handle('file:pickImages', async (e) => {
  const r = await dialog.showOpenDialog(W(e), { title: 'Insert Picture', filters: [{ name: 'Pictures', extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'svg', 'webp'] }], properties: ['openFile', 'multiSelections'] });
  if (r.canceled) return [];
  return r.filePaths.map((f) => { const d = fs.readFileSync(f); return { name: path.basename(f), ext: path.extname(f).slice(1).toLowerCase(), data: d.buffer.slice(d.byteOffset, d.byteOffset + d.byteLength) }; });
});
ipcMain.handle('file:exportPdf', async (e, { name }) => {
  const win = W(e);
  const r = await dialog.showSaveDialog(win, { title: 'Export to PDF', defaultPath: path.join(app.getPath('documents'), `${name || 'Book1'}.pdf`), filters: [SAVE_FILTERS.pdf] });
  if (r.canceled || !r.filePath) return null;
  const pdf = await win.webContents.printToPDF({ printBackground: true, preferCSSPageSize: true, margins: { marginType: 'none' } });
  fs.writeFileSync(r.filePath, pdf);
  shell.showItemInFolder(r.filePath);
  return r.filePath;
});
ipcMain.handle('app:capture', async (e, rect) => (await W(e).webContents.capturePage(rect)).toPNG().toString('base64'));
ipcMain.handle('app:recent', () => readRecent().filter((r) => fs.existsSync(r.path)));
ipcMain.handle('app:removeRecent', (_e, file) => { writeRecent(readRecent().filter((r) => r.path !== file)); return true; });
ipcMain.handle('app:confirmClose', (e, { dirty, name }) => {
  const win = W(e);
  if (dirty) {
    const r = dialog.showMessageBoxSync(win, { type: 'warning', title: 'geeSheets', message: `Do you want to save the changes you made to ${name}?`, detail: 'Your changes will be lost if you don\'t save them.', buttons: ['Save', 'Don\'t Save', 'Cancel'], defaultId: 0, cancelId: 2, noLink: true });
    if (r === 2) return 'cancel';
    if (r === 0) return 'save';
  }
  win._forceClose = true; win.close();
  return 'closed';
});
ipcMain.handle('app:forceClose', (e) => { const w = W(e); w._forceClose = true; w.close(); return true; });
ipcMain.handle('app:newWindow', () => { createWindow(); return true; });
ipcMain.handle('app:openExternal', (_e, url) => { if (/^https?:|^mailto:/i.test(url)) shell.openExternal(url); return true; });
ipcMain.handle('app:showItem', (_e, p) => { shell.showItemInFolder(p); return true; });
ipcMain.handle('app:print', (e) => new Promise((res) => W(e).webContents.print({ printBackground: true }, (ok) => res(ok))));
ipcMain.handle('app:dark', () => nativeTheme.shouldUseDarkColors);
ipcMain.handle('win:minimize', (e) => { W(e).minimize(); return true; });
ipcMain.handle('win:maximize', (e) => { const w = W(e); if (w.isMaximized()) w.unmaximize(); else w.maximize(); return w.isMaximized(); });
ipcMain.handle('win:close', (e) => { W(e).close(); return true; });

// Google: errors are returned as values so the renderer can show friendly messages.
const wrap = (fn) => async (_e, arg) => { try { return { ok: true, data: await fn(arg) } } catch (err) { return { ok: false, error: err.message, status: err.status || 0 }; } };
ipcMain.handle('g:status', wrap(() => google.status()));
ipcMain.handle('g:setClient', wrap((a) => google.setClient(a)));
ipcMain.handle('g:clearClient', wrap(() => google.clearClient()));
ipcMain.handle('g:signIn', wrap(() => google.signIn()));
ipcMain.handle('g:signOut', wrap(() => google.signOut()));
ipcMain.handle('g:api', wrap((a) => google.api(a)));
ipcMain.handle('g:pickClientFile', async (e) => {
  const r = await dialog.showOpenDialog(W(e), { title: 'Choose the OAuth client file downloaded from Google Cloud', filters: [{ name: 'JSON', extensions: ['json'] }], properties: ['openFile'] });
  if (r.canceled || !r.filePaths[0]) return null;
  return fs.readFileSync(r.filePaths[0], 'utf8');
});

if (!selftest && !app.requestSingleInstanceLock()) app.quit();
else {
  app.on('second-instance', (_e, argv) => {
    const f = argv.find((a) => SHEET_EXT.test(a) && fs.existsSync(a));
    if (f) createWindow(f);
    else { const w = [...windows][0]; if (w) { if (w.isMinimized()) w.restore(); w.focus(); } }
  });
  app.whenReady().then(() => { Menu.setApplicationMenu(null); createWindow(selftest ? null : fileArg()); });
  app.on('window-all-closed', () => app.quit());
}
