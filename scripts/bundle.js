// Copies/bundles third-party libraries into src/renderer/vendor (the renderer is sandboxed, so no require()).
// Runs automatically before packaging; run by hand with `npm run bundle`.
const fs = require('fs');
const path = require('path');
const root = path.join(__dirname, '..');
const out = path.join(root, 'src', 'renderer', 'vendor');
fs.mkdirSync(out, { recursive: true });

const copy = (from, to) => { fs.copyFileSync(path.join(root, 'node_modules', from), path.join(out, to)); console.log('copied', to); };
copy('exceljs/dist/exceljs.min.js', 'exceljs.min.js');
copy('xlsx/dist/xlsx.full.min.js', 'xlsx.full.min.js');
copy('chart.js/dist/chart.umd.js', 'chart.umd.js');
copy('jszip/dist/jszip.min.js', 'jszip.min.js');

require('esbuild').buildSync({
  stdin: {
    contents: "const F = require('fast-formula-parser'); window.FFP = { FormulaParser: F, DepParser: F.DepParser, FormulaError: F.FormulaError, SSF: F.SSF, MAX_ROW: F.MAX_ROW, MAX_COLUMN: F.MAX_COLUMN };",
    resolveDir: root,
  },
  bundle: true, format: 'iife', platform: 'browser', minify: true, target: 'chrome120',
  outfile: path.join(out, 'formula.js'),
  logLevel: 'warning',
});
console.log('bundled formula.js', (fs.statSync(path.join(out, 'formula.js')).size / 1024).toFixed(0), 'KB');
