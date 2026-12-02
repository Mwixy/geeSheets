// Renders the app icon (a Material Symbols glyph on an orange tile) to PNGs and .ico: `npm run icon`
const { app, BrowserWindow } = require('electron');
const fs = require('fs');
const path = require('path');

const root = path.join(__dirname, '..');
const out = path.join(root, 'build', 'icons');
const sizes = [16, 24, 32, 48, 64, 128, 256, 512];
const GLYPH = 'table_view';
const cssUrl = 'file:///' + path.join(root, 'node_modules/material-symbols/outlined.css').replace(/\\/g, '/');

const html = `<!doctype html><html><head><link rel="stylesheet" href="${cssUrl}">
<style>html,body{margin:0;background:transparent}
.tile{width:512px;height:512px;box-sizing:border-box;border-radius:116px;background:linear-gradient(135deg,#33c481 0%,#107c41 55%,#0b5a2e 100%);display:flex;align-items:center;justify-content:center;position:relative;overflow:hidden}
.tile::before{content:'';position:absolute;inset:0;background:linear-gradient(180deg,rgba(255,255,255,.18),rgba(255,255,255,0) 45%)}
.ms{font-family:'Material Symbols Outlined';font-size:340px;color:#fff;font-variation-settings:'FILL' 1,'wght' 500,'GRAD' 0,'opsz' 48;filter:drop-shadow(0 10px 14px rgba(6,50,25,.4));line-height:1;position:relative}
</style></head><body><div class="tile"><span class="ms">${GLYPH}</span></div></body></html>`;

app.whenReady().then(async () => {
  fs.mkdirSync(out, { recursive: true });
  const win = new BrowserWindow({ width: 512, height: 512, show: false, transparent: true, frame: false, useContentSize: true, webPreferences: { offscreen: true } });
  const tmp = path.join(root, 'build', 'icon-src.html');
  fs.writeFileSync(tmp, html);
  await win.loadFile(tmp);
  await win.webContents.executeJavaScript(`document.fonts.load("340px 'Material Symbols Outlined'", '${GLYPH}').then(() => document.fonts.ready).then(() => true)`);
  await new Promise((r) => setTimeout(r, 500));
  const img = await win.webContents.capturePage({ x: 0, y: 0, width: 512, height: 512 });
  fs.unlinkSync(tmp);
  for (const s of sizes) fs.writeFileSync(path.join(out, `${s}x${s}.png`), img.resize({ width: s, height: s, quality: 'best' }).toPNG());
  fs.writeFileSync(path.join(root, 'src', 'renderer', 'logo.png'), img.resize({ width: 128, height: 128, quality: 'best' }).toPNG());
  const icoSizes = [16, 24, 32, 48, 64, 128, 256];
  const pngs = icoSizes.map((s) => img.resize({ width: s, height: s, quality: 'best' }).toPNG());
  const head = Buffer.alloc(6); head.writeUInt16LE(0, 0); head.writeUInt16LE(1, 2); head.writeUInt16LE(pngs.length, 4);
  let off = 6 + 16 * pngs.length; const dir = [];
  pngs.forEach((b, i) => { const e = Buffer.alloc(16); const s = icoSizes[i]; e.writeUInt8(s >= 256 ? 0 : s, 0); e.writeUInt8(s >= 256 ? 0 : s, 1); e.writeUInt16LE(1, 4); e.writeUInt16LE(32, 6); e.writeUInt32LE(b.length, 8); e.writeUInt32LE(off, 12); off += b.length; dir.push(e); });
  fs.writeFileSync(path.join(root, 'build', 'icon.ico'), Buffer.concat([head, ...dir, ...pngs]));
  console.log('Icons written to', out);
  app.quit();
});
