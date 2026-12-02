'use strict';
/* geeSheets — Google Drive & Google Sheets: list, open, convert, auto-save, live refresh */
(function (GS) {
  const GG = GS.google = { state: { configured: false, signedIn: false, user: null } };
  const H = () => window.host?.google;
  const SHEETS = 'https://sheets.googleapis.com/v4/spreadsheets';
  const DRIVE = 'https://www.googleapis.com/drive/v3/files';
  const UPLOAD = 'https://www.googleapis.com/upload/drive/v3/files';
  const MIME_SHEET = 'application/vnd.google-apps.spreadsheet';
  const MIME_XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const api = (method, url, body, raw) => H().api({ method, url, body, raw });

  GG.refreshStatus = async () => { try { GG.state = await H().status(); } catch { GG.state = { configured: false, signedIn: false }; } GS.renderAccountChip?.(); return GG.state; };
  GG.signIn = async () => { try { GS.busy('Finish signing in with Google in your browser…'); GG.state = await H().signIn(); GS.toast(`Signed in as ${GG.state.user?.email || 'Google user'}`); } catch (e) { if (e.message === 'not-configured') GS.showBackstage('account'); else GS.toast(e.message); } finally { GS.busy(); GS.renderAccountChip?.(); } return GG.state; };
  GG.signOut = async () => { GG.state = await H().signOut(); GS.renderAccountChip?.(); GS.toast('Signed out of Google.'); };
  GG.ready = () => GG.state.signedIn;

  // ------------------------------------------------------------------ Drive listing
  GG.list = async (kind = 'recent', search = '') => {
    let q = `(mimeType='${MIME_SHEET}' or mimeType='${MIME_XLSX}') and trashed=false`;
    if (kind === 'shared') q += ' and sharedWithMe';
    if (kind === 'mine') q += " and 'me' in owners";
    if (kind === 'starred') q += ' and starred';
    if (search) q += ` and name contains '${search.replace(/\\/g, '\\\\').replace(/'/g, "\\'")}'`;
    const orderBy = kind === 'shared' ? 'sharedWithMeTime desc' : kind === 'recent' ? 'viewedByMeTime desc' : 'modifiedTime desc';
    const fields = 'files(id,name,mimeType,modifiedTime,viewedByMeTime,sharedWithMeTime,starred,owners(displayName,emailAddress,me),capabilities(canEdit),webViewLink)';
    const url = `${DRIVE}?${new URLSearchParams({ q, orderBy, pageSize: '60', fields, supportsAllDrives: 'true', includeItemsFromAllDrives: 'true' })}`;
    const r = await api('GET', url);
    return r.files || [];
  };

  // ------------------------------------------------------------------ colours & formats
  const rgb = (c) => { if (!c) return null; const x = c.rgbColor || c; if (x.red == null && x.green == null && x.blue == null && !c.rgbColor) return null; const h = (v) => Math.round((v || 0) * 255).toString(16).padStart(2, '0'); return `#${h(x.red)}${h(x.green)}${h(x.blue)}`.toUpperCase(); };
  let THEME = {};
  const colorStyle = (cs, legacy) => { if (cs?.themeColor) return THEME[cs.themeColor] || null; if (cs?.rgbColor) return rgb(cs.rgbColor); return legacy ? rgb(legacy) : null; };
  const toRgb = (hex) => { if (!hex) return undefined; const n = parseInt(hex.replace('#', ''), 16); return { red: (n >> 16 & 255) / 255, green: (n >> 8 & 255) / 255, blue: (n & 255) / 255 }; };
  const DEFAULT_PATTERNS = { PERCENT: '0.00%', CURRENCY: '"$"#,##0.00', DATE: () => GS.locale.dateFmt, TIME: 'h:mm:ss', DATE_TIME: () => `${GS.locale.dateFmt} h:mm:ss`, SCIENTIFIC: '0.00E+00', TEXT: '@', NUMBER: '#,##0.00' };
  function styleIn(f) {
    if (!f) return null; const s = {};
    if (f.numberFormat) { const p = f.numberFormat.pattern || (typeof DEFAULT_PATTERNS[f.numberFormat.type] === 'function' ? DEFAULT_PATTERNS[f.numberFormat.type]() : DEFAULT_PATTERNS[f.numberFormat.type]); if (p && p !== 'General') s.numFmt = p; }
    const bg = colorStyle(f.backgroundColorStyle, f.backgroundColor); if (bg && bg !== '#FFFFFF') s.fill = bg;
    const t = f.textFormat;
    if (t) { const font = {}; if (t.fontFamily && t.fontFamily !== 'Arial') font.name = t.fontFamily; if (t.fontSize && t.fontSize !== 10) font.size = t.fontSize; if (t.bold) font.bold = true; if (t.italic) font.italic = true; if (t.underline) font.underline = true; if (t.strikethrough) font.strike = true; const fc = colorStyle(t.foregroundColorStyle, t.foregroundColor); if (fc && fc !== '#000000') font.color = fc; if (Object.keys(font).length) s.font = font; }
    const a = {}; if (f.horizontalAlignment) a.h = f.horizontalAlignment.toLowerCase(); if (f.verticalAlignment) a.v = { TOP: 'top', MIDDLE: 'center', BOTTOM: 'bottom' }[f.verticalAlignment]; if (f.wrapStrategy === 'WRAP') a.wrap = true; if (Object.keys(a).length) s.align = a;
    if (f.borders) { const b = {}; const map = { SOLID: 'thin', SOLID_MEDIUM: 'medium', SOLID_THICK: 'thick', DASHED: 'dashed', DOTTED: 'dotted', DOUBLE: 'double' }; for (const [k, side] of [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']]) { const x = f.borders[side]; if (x && x.style && x.style !== 'NONE') b[k] = { style: map[x.style] || 'thin', color: colorStyle(x.colorStyle, x.color) || '#000000' }; } if (Object.keys(b).length) s.border = b; }
    return Object.keys(s).length ? s : null;
  }
  function styleOut(s, link) {
    s = s || {}; const f = {};
    if (s.numFmt) { const isDate = GS.isDateFmt(s.numFmt); f.numberFormat = { type: s.numFmt === '@' ? 'TEXT' : isDate ? (/[hs]/i.test(s.numFmt.replace(/"[^"]*"/g, '')) ? (/[dy]/i.test(s.numFmt) ? 'DATE_TIME' : 'TIME') : 'DATE') : /%/.test(s.numFmt) ? 'PERCENT' : /E\+/i.test(s.numFmt) ? 'SCIENTIFIC' : /[$€£₺¥]/.test(s.numFmt) ? 'CURRENCY' : 'NUMBER', pattern: s.numFmt }; }
    if (s.fill) f.backgroundColorStyle = { rgbColor: toRgb(s.fill) };
    const t = {}; const fo = s.font || {};
    if (fo.name) t.fontFamily = fo.name; if (fo.size) t.fontSize = fo.size; if (fo.bold) t.bold = true; if (fo.italic) t.italic = true; if (fo.underline) t.underline = true; if (fo.strike) t.strikethrough = true; if (fo.color) t.foregroundColorStyle = { rgbColor: toRgb(fo.color) };
    if (link) t.link = { uri: link };
    if (Object.keys(t).length) f.textFormat = t;
    if (s.align?.h) f.horizontalAlignment = s.align.h.toUpperCase();
    if (s.align?.v) f.verticalAlignment = { top: 'TOP', center: 'MIDDLE', bottom: 'BOTTOM' }[s.align.v];
    if (s.align?.wrap) f.wrapStrategy = 'WRAP';
    if (s.border) { const map = { thin: 'SOLID', medium: 'SOLID_MEDIUM', thick: 'SOLID_THICK', dashed: 'DASHED', dotted: 'DOTTED', double: 'DOUBLE', hair: 'DOTTED', mediumDashed: 'DASHED' }; f.borders = {}; for (const [k, side] of [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']]) if (s.border[k]) f.borders[side] = { style: map[s.border[k].style] || 'SOLID', colorStyle: { rgbColor: toRgb(s.border[k].color || '#000000') } }; }
    return f;
  }
  const valIn = (x) => { if (!x) return undefined; if ('numberValue' in x) return x.numberValue; if ('stringValue' in x) return x.stringValue; if ('boolValue' in x) return x.boolValue; if ('errorValue' in x) return GS.ERR(x.errorValue.type === 'DIVIDE_BY_ZERO' ? '#DIV/0!' : x.errorValue.type === 'VALUE' ? '#VALUE!' : x.errorValue.type === 'REF' ? '#REF!' : x.errorValue.type === 'NAME' ? '#NAME?' : x.errorValue.type === 'NUM' ? '#NUM!' : x.errorValue.type === 'N_A' ? '#N/A' : x.errorValue.type === 'LOADING' ? '#N/A' : '#ERROR!'); return undefined; };
  const valOut = (cell) => { if (!cell) return {}; if (cell.f != null) return { formulaValue: `=${cell.f}` }; const v = cell.v; if (v == null) return {}; if (typeof v === 'number') return { numberValue: v }; if (typeof v === 'boolean') return { boolValue: v }; if (GS.isErr(v)) return { formulaValue: `=${v.e === '#N/A' ? 'NA()' : `ERROR.TYPE(1/0)`}` }; return { stringValue: String(v) }; };
  function dvIn(d) {
    const c = d.condition || {}; const vals = (c.values || []).map((x) => x.userEnteredValue);
    if (c.type === 'BOOLEAN') return { type: 'checkbox', checked: vals[0] != null ? (/^true$/i.test(vals[0]) ? true : vals[0]) : true, unchecked: vals[1] };
    if (c.type === 'ONE_OF_LIST') return { type: 'list', values: vals, strict: !!d.strict, showArrow: d.showCustomUi !== false, chips: true };
    if (c.type === 'ONE_OF_RANGE') return { type: 'list', range: String(vals[0] || '').replace(/^=/, ''), strict: !!d.strict, showArrow: d.showCustomUi !== false, chips: true };
    const ops = { NUMBER_BETWEEN: 'between', NUMBER_NOT_BETWEEN: 'notBetween', NUMBER_GREATER: 'gt', NUMBER_GREATER_THAN_EQ: 'ge', NUMBER_LESS: 'lt', NUMBER_LESS_THAN_EQ: 'le', NUMBER_EQ: 'eq', NUMBER_NOT_EQ: 'ne' };
    if (ops[c.type]) return { type: 'decimal', op: ops[c.type], values: vals, strict: !!d.strict };
    return { type: 'custom', gtype: c.type, values: vals, strict: false, raw: d };
  }
  function dvOut(dv) {
    if (!dv) return undefined;
    const uv = (v) => ({ userEnteredValue: String(v) });
    if (dv.type === 'checkbox') return { condition: { type: 'BOOLEAN', values: dv.checked !== true && dv.checked != null ? [uv(dv.checked), ...(dv.unchecked != null ? [uv(dv.unchecked)] : [])] : [] }, strict: true };
    if (dv.type === 'list') return dv.range ? { condition: { type: 'ONE_OF_RANGE', values: [uv(`=${dv.range}`)] }, strict: dv.strict !== false, showCustomUi: dv.showArrow !== false } : { condition: { type: 'ONE_OF_LIST', values: (dv.values || []).map(uv) }, strict: dv.strict !== false, showCustomUi: dv.showArrow !== false };
    const ops = { between: 'NUMBER_BETWEEN', notBetween: 'NUMBER_NOT_BETWEEN', gt: 'NUMBER_GREATER', ge: 'NUMBER_GREATER_THAN_EQ', lt: 'NUMBER_LESS', le: 'NUMBER_LESS_THAN_EQ', eq: 'NUMBER_EQ', ne: 'NUMBER_NOT_EQ' };
    if (['decimal', 'whole', 'number'].includes(dv.type)) return { condition: { type: ops[dv.op || 'between'], values: (dv.values || []).filter((v) => v !== '' && v != null).map(uv) }, strict: dv.strict !== false };
    if (dv.type === 'custom' && dv.raw) return dv.raw;
    return undefined;
  }
  const gr = (g, gid) => ({ sheetId: gid, startRowIndex: g.r1, endRowIndex: g.r2 + 1, startColumnIndex: g.c1, endColumnIndex: g.c2 + 1 });
  const grIn = (x) => ({ r1: x.startRowIndex || 0, c1: x.startColumnIndex || 0, r2: (x.endRowIndex ?? GS.MAX_ROWS) - 1, c2: (x.endColumnIndex ?? GS.MAX_COLS) - 1 });
  function cfIn(rule) {
    const ranges = (rule.ranges || []).map(grIn);
    if (rule.gradientRule) { const g = rule.gradientRule; const cols = [g.minpoint, g.midpoint, g.maxpoint].filter(Boolean).map((p) => colorStyle(p.colorStyle, p.color) || '#FFFFFF'); return { ranges, type: 'colorScale', colors: cols, g: true }; }
    const b = rule.booleanRule; if (!b) return null; const c = b.condition || {}; const vals = (c.values || []).map((x) => x.userEnteredValue);
    const style = {}; const bg = colorStyle(b.format?.backgroundColorStyle, b.format?.backgroundColor); if (bg) style.fill = bg; const t = b.format?.textFormat; if (t) { style.font = {}; const fc = colorStyle(t.foregroundColorStyle, t.foregroundColor); if (fc) style.font.color = fc; if (t.bold) style.font.bold = true; if (t.italic) style.font.italic = true; if (t.strikethrough) style.font.strike = true; }
    const num = { NUMBER_GREATER: 'gt', NUMBER_GREATER_THAN_EQ: 'ge', NUMBER_LESS: 'lt', NUMBER_LESS_THAN_EQ: 'le', NUMBER_EQ: 'eq', NUMBER_NOT_EQ: 'ne', NUMBER_BETWEEN: 'between', NUMBER_NOT_BETWEEN: 'notBetween' };
    if (num[c.type]) return { ranges, type: 'cellIs', op: num[c.type], values: vals, style };
    const txt = { TEXT_CONTAINS: 'contains', TEXT_NOT_CONTAINS: 'notContains', TEXT_STARTS_WITH: 'begins', TEXT_ENDS_WITH: 'ends' };
    if (txt[c.type]) return { ranges, type: 'text', op: txt[c.type], values: vals, style };
    if (c.type === 'TEXT_EQ') return { ranges, type: 'cellIs', op: 'eq', values: vals, style };
    if (c.type === 'BLANK') return { ranges, type: 'blank', style }; if (c.type === 'NOT_BLANK') return { ranges, type: 'notBlank', style };
    if (c.type === 'CUSTOM_FORMULA') return { ranges, type: 'formula', values: vals.map((v) => String(v).replace(/^=/, '')), style };
    return { ranges, type: 'unsupported', raw: rule, style };
  }
  function cfOut(R, gid) {
    if (R.raw) return { ...R.raw, ranges: R.ranges.map((g) => gr(g, gid)) };
    const ranges = R.ranges.map((g) => gr(g, gid)); const fmt = {}; if (R.style?.fill) fmt.backgroundColorStyle = { rgbColor: toRgb(R.style.fill) }; if (R.style?.font) { fmt.textFormat = {}; if (R.style.font.color) fmt.textFormat.foregroundColorStyle = { rgbColor: toRgb(R.style.font.color) }; if (R.style.font.bold) fmt.textFormat.bold = true; if (R.style.font.italic) fmt.textFormat.italic = true; }
    const uv = (v) => ({ userEnteredValue: String(v) });
    if (R.type === 'colorScale') { const pts = R.colors.map((c) => ({ colorStyle: { rgbColor: toRgb(c) } })); return { ranges, gradientRule: R.colors.length === 3 ? { minpoint: { ...pts[0], type: 'MIN' }, midpoint: { ...pts[1], type: 'PERCENTILE', value: '50' }, maxpoint: { ...pts[2], type: 'MAX' } } : { minpoint: { ...pts[0], type: 'MIN' }, maxpoint: { ...pts[1], type: 'MAX' } } }; }
    const cond = R.type === 'cellIs' ? { type: { gt: 'NUMBER_GREATER', ge: 'NUMBER_GREATER_THAN_EQ', lt: 'NUMBER_LESS', le: 'NUMBER_LESS_THAN_EQ', eq: Number.isFinite(+R.values[0]) ? 'NUMBER_EQ' : 'TEXT_EQ', ne: 'NUMBER_NOT_EQ', between: 'NUMBER_BETWEEN', notBetween: 'NUMBER_NOT_BETWEEN' }[R.op], values: R.values.filter((v) => v !== '' && v != null).map(uv) }
      : R.type === 'text' ? { type: { contains: 'TEXT_CONTAINS', notContains: 'TEXT_NOT_CONTAINS', begins: 'TEXT_STARTS_WITH', ends: 'TEXT_ENDS_WITH' }[R.op], values: [uv(R.values[0])] }
        : R.type === 'blank' ? { type: 'BLANK' } : R.type === 'notBlank' ? { type: 'NOT_BLANK' } : R.type === 'formula' ? { type: 'CUSTOM_FORMULA', values: [uv(`=${String(R.values[0]).replace(/^=/, '')}`)] } : null;
    return cond ? { ranges, booleanRule: { condition: cond, format: fmt } } : null;
  }

  // ------------------------------------------------------------------ open a Google Sheet
  const FIELDS = 'spreadsheetId,spreadsheetUrl,properties(title,locale,timeZone,spreadsheetTheme),namedRanges,sheets(properties,merges,conditionalFormats,basicFilter,data(startRow,startColumn,rowData(values(userEnteredValue,effectiveValue,userEnteredFormat(numberFormat,backgroundColor,backgroundColorStyle,textFormat,horizontalAlignment,verticalAlignment,wrapStrategy,borders),dataValidation,hyperlink,note)),rowMetadata(pixelSize,hiddenByUser,hiddenByFilter),columnMetadata(pixelSize,hiddenByUser)))';
  GG.fetchWorkbook = async (id) => {
    const j = await api('GET', `${SHEETS}/${id}?includeGridData=true&fields=${encodeURIComponent(FIELDS)}`);
    THEME = {}; (j.properties?.spreadsheetTheme?.themeColors || []).forEach((t) => { THEME[t.colorType] = rgb(t.color?.rgbColor || {}); });
    const wb = GS.newWorkbook(); wb.sheets = []; wb.props.title = j.properties?.title || '';
    for (const S of j.sheets || []) {
      const p = S.properties; const s = GS.newSheet(p.title, { gid: p.sheetId }); wb.sheets.push(s);
      const gp = p.gridProperties || {};
      s.frozen = { rows: gp.frozenRowCount || 0, cols: gp.frozenColumnCount || 0 }; s.gridlines = !gp.hideGridlines; s.hidden = !!p.hidden; s.rtl = !!p.rightToLeft;
      s.rowCount = gp.rowCount; s.colCount = gp.columnCount;
      s.tabColor = colorStyle(p.tabColorStyle, p.tabColor);
      s.rows.def = 21; s.cols.def = 100;
      for (const D of S.data || []) {
        const r0 = D.startRow || 0, c0 = D.startColumn || 0;
        (D.rowMetadata || []).forEach((m, i) => { if (m.pixelSize && m.pixelSize !== 21) s.rows.set(r0 + i, m.pixelSize); if (m.hiddenByUser || m.hiddenByFilter) s.rows.hide(r0 + i, true); });
        (D.columnMetadata || []).forEach((m, i) => { if (m.pixelSize && m.pixelSize !== 100) s.cols.set(c0 + i, m.pixelSize); if (m.hiddenByUser) s.cols.hide(c0 + i, true); });
        (D.rowData || []).forEach((row, ri) => (row.values || []).forEach((v, ci) => {
          const out = {}; const uv = v.userEnteredValue;
          if (uv?.formulaValue) { out.f = uv.formulaValue.replace(/^=/, ''); const ev = valIn(v.effectiveValue); out.ev = ev === undefined ? null : ev; out.v = out.ev; }
          else { const x = valIn(uv); if (x !== undefined) out.v = x; }
          const st = styleIn(v.userEnteredFormat); if (st) out.s = st;
          if (v.hyperlink) out.link = v.hyperlink; else if (v.userEnteredFormat?.textFormat?.link?.uri) out.link = v.userEnteredFormat.textFormat.link.uri;
          if (v.note) out.note = v.note;
          if (v.dataValidation) out.dv = dvIn(v.dataValidation);
          if (Object.keys(out).length) s.cells.set(GS.key(r0 + ri, c0 + ci), out);
        }));
      }
      (S.merges || []).forEach((m) => s.merges.push(grIn(m)));
      (S.conditionalFormats || []).forEach((rule) => { const R = cfIn(rule); if (R) s.cf.push(R); });
      s.remoteCf = (S.conditionalFormats || []).length;
      if (S.basicFilter?.range) { const g = grIn(S.basicFilter.range); const u = GS.used(s); s.filter = { ...g, r2: Math.min(g.r2, Math.max(u.r2, g.r1)), c2: Math.min(g.c2, Math.max(u.c2, g.c1)), crit: {}, hiddenRows: [] }; }
    }
    (j.namedRanges || []).forEach((n) => { const sh = wb.sheets.find((x) => x.gid === (n.range.sheetId || 0)); if (sh) wb.names[n.name] = `${GS.quoteSheet(sh.name)}!${GS.rangeAddr(grIn(n.range)).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')}`; });
    if (!wb.sheets.length) wb.sheets.push(GS.newSheet('Sheet1'));
    return { wb, url: j.spreadsheetUrl, title: j.properties?.title };
  };

  GG.open = async (file) => {
    if (!GG.ready()) { await GG.signIn(); if (!GG.ready()) return; }
    if (GS.dirty && !(await GS.saveGuard())) return;
    GS.busy(`Opening ${file.name}…`);
    try {
      if (file.mimeType === MIME_XLSX) {
        const buf = await api('GET', `${DRIVE}/${file.id}?alt=media&supportsAllDrives=true`, null, true);
        const res = await GS.io.read(buf, file.name);
        GS.loadWorkbook(res.wb, { name: file.name.replace(/\.xlsx$/i, ''), source: { type: 'drivefile', id: file.id, name: file.name, canEdit: file.capabilities?.canEdit !== false, webViewLink: file.webViewLink } });
        if (file.capabilities?.canEdit === false) GS.setReadOnly(true, 'You have view-only access to this file in Google Drive.');
        GS.toast('Opened from Google Drive. Changes are uploaded back automatically.');
      } else {
        const { wb, url } = await GG.fetchWorkbook(file.id);
        const meta = await api('GET', `${DRIVE}/${file.id}?fields=version,capabilities(canEdit),webViewLink,name&supportsAllDrives=true`);
        GS.loadWorkbook(wb, { name: meta.name || file.name, source: { type: 'google', id: file.id, url, canEdit: meta.capabilities?.canEdit !== false, version: meta.version } }, { keepRemote: true });
        if (meta.capabilities?.canEdit === false) GS.setReadOnly(true, 'You have view-only access to this Google Sheet. Ask the owner for edit access to make changes.');
      }
      rememberRecent(file);
      startPolling();
    } catch (e) { GS.toast(`Couldn't open "${file.name}": ${e.message}`, 6000); }
    finally { GS.busy(); }
  };
  function rememberRecent(file) { try { const list = JSON.parse(localStorage.getItem('gs-grecent') || '[]').filter((x) => x.id !== file.id); list.unshift({ id: file.id, name: file.name, mimeType: file.mimeType, time: Date.now(), owner: file.owners?.[0]?.me ? 'me' : file.owners?.[0]?.displayName || '' }); localStorage.setItem('gs-grecent', JSON.stringify(list.slice(0, 30))); } catch { /* storage off */ } }
  GG.localRecent = () => { try { return JSON.parse(localStorage.getItem('gs-grecent') || '[]'); } catch { return []; } };

  // ------------------------------------------------------------------ sync: local ops -> batchUpdate
  const Q = { reqs: [], dirty: new Map(), timer: null, flushing: false, status: 'saved' };
  const src = () => GS.source;
  const isG = () => src()?.type === 'google' && src()?.canEdit && GG.ready();
  const setStatus = (st, msg) => { Q.status = st; GS.setSyncStatus?.(st, msg); };
  function sealCells() { // turn pending cell edits into updateCells requests (grouped by contiguous runs)
    if (!Q.dirty.size) return;
    const bySheet = new Map();
    for (const [k, fields] of Q.dirty) { const [sid, rr, cc] = k.split('|'); if (!bySheet.has(sid)) bySheet.set(sid, []); bySheet.get(sid).push({ r: +rr, c: +cc, fields }); }
    Q.dirty.clear();
    for (const [sid, list] of bySheet) {
      const s = GS.wb.sheets.find((x) => String(x.id) === sid); if (!s) continue;
      list.sort((a, b) => a.r - b.r || a.c - b.c);
      let run = null;
      const push = () => { if (!run) return; Q.reqs.push({ sheet: s, build: buildCells(s, run) }); run = null; };
      for (const it of list) {
        if (run && it.r === run.r && it.c === run.c2 + 1 && sameFields(run.fields, it.fields)) { run.c2 = it.c; run.cells.push(cellNow(s, it.r, it.c)); }
        else { push(); run = { r: it.r, c1: it.c, c2: it.c, fields: it.fields, cells: [cellNow(s, it.r, it.c)] }; }
      }
      push();
    }
  }
  const sameFields = (a, b) => a.size === b.size && [...a].every((x) => b.has(x));
  const cellNow = (s, r, c) => { const cell = GS.getCell(s, r, c); return cell ? JSON.parse(JSON.stringify(cell)) : null; };
  function buildCells(s, run) {
    const f = run.fields; const fields = [];
    if (f.has('v') || f.has('f')) fields.push('userEnteredValue');
    if (f.has('s') || f.has('link')) fields.push('userEnteredFormat');
    if (f.has('note')) fields.push('note'); if (f.has('dv')) fields.push('dataValidation');
    return () => ({ updateCells: { start: { sheetId: s.gid, rowIndex: run.r, columnIndex: run.c1 }, rows: [{ values: run.cells.map((cell) => { const o = {}; if (fields.includes('userEnteredValue')) o.userEnteredValue = valOut(cell); if (fields.includes('userEnteredFormat')) o.userEnteredFormat = styleOut(cell?.s, cell?.link); if (fields.includes('note')) o.note = cell?.note || ''; if (fields.includes('dataValidation')) { const d = dvOut(cell?.dv); if (d) o.dataValidation = d; } return o; }) }], fields: fields.join(',') || 'userEnteredValue' } });
  }
  const runs = (list) => { const s = [...list].sort((a, b) => a - b); const out = []; for (const i of s) { const last = out[out.length - 1]; if (last && i === last[1] + 1) last[1] = i; else out.push([i, i]); } return out; };
  function onOp(op) {
    if (!isG()) return;
    if (op.t === 'pre') { sealCells(); return; }
    const s = op.sh;
    if (op.t === 'cell') {
      if (!s?.gid && s?.gid !== 0 && !s.pendingAdd) return;
      const k = `${s.id}|${op.r}|${op.c}`; const set = Q.dirty.get(k) || new Set(); op.fields.forEach((x) => set.add(x)); Q.dirty.set(k, set); schedule(); return;
    }
    if (op.t === 'tx' || op.t === 'undo' || op.t === 'redo') { schedule(); return; }
    sealCells();
    const R = (fn) => Q.reqs.push({ sheet: s, build: fn });
    switch (op.t) {
      case 'insertDim': R(() => ({ insertDimension: { range: { sheetId: s.gid, dimension: op.axis === 'r' ? 'ROWS' : 'COLUMNS', startIndex: op.at, endIndex: op.at + op.n }, inheritFromBefore: op.at > 0 } })); break;
      case 'deleteDim': R(() => ({ deleteDimension: { range: { sheetId: s.gid, dimension: op.axis === 'r' ? 'ROWS' : 'COLUMNS', startIndex: op.at, endIndex: op.at + op.n } } })); break;
      case 'shiftCells': R(() => (op.dir > 0 ? { insertRange: { range: gr(op.g, s.gid), shiftDimension: op.axis === 'c' ? 'COLUMNS' : 'ROWS' } } : { deleteRange: { range: gr(op.g, s.gid), shiftDimension: op.axis === 'c' ? 'COLUMNS' : 'ROWS' } })); break;
      case 'dimSize': if (op.each) Object.entries(op.each).forEach(([i, px]) => R(() => ({ updateDimensionProperties: { range: { sheetId: s.gid, dimension: op.axis === 'r' ? 'ROWS' : 'COLUMNS', startIndex: +i, endIndex: +i + 1 }, properties: { pixelSize: Math.round(px) }, fields: 'pixelSize' } }))); else runs(op.list).forEach(([a, b]) => R(() => ({ updateDimensionProperties: { range: { sheetId: s.gid, dimension: op.axis === 'r' ? 'ROWS' : 'COLUMNS', startIndex: a, endIndex: b + 1 }, properties: { pixelSize: Math.round(op.px) }, fields: 'pixelSize' } }))); break;
      case 'dimHide': runs(op.list).forEach(([a, b]) => R(() => ({ updateDimensionProperties: { range: { sheetId: s.gid, dimension: op.axis === 'r' ? 'ROWS' : 'COLUMNS', startIndex: a, endIndex: b + 1 }, properties: { hiddenByUser: op.on }, fields: 'hiddenByUser' } }))); break;
      case 'merge': if (op.kind === 'across') R(() => ({ mergeCells: { range: gr(op.g, s.gid), mergeType: 'MERGE_ROWS' } })); else R(() => ({ mergeCells: { range: gr(op.g, s.gid), mergeType: 'MERGE_ALL' } })); break;
      case 'unmerge': R(() => ({ unmergeCells: { range: gr(op.g, s.gid) } })); break;
      case 'merges': break;
      case 'frozen': R(() => ({ updateSheetProperties: { properties: { sheetId: s.gid, gridProperties: { frozenRowCount: s.frozen.rows, frozenColumnCount: s.frozen.cols } }, fields: 'gridProperties.frozenRowCount,gridProperties.frozenColumnCount' } })); break;
      case 'renameSheet': R(() => ({ updateSheetProperties: { properties: { sheetId: s.gid, title: s.name }, fields: 'title' } })); break;
      case 'tabColor': R(() => ({ updateSheetProperties: { properties: { sheetId: s.gid, tabColorStyle: s.tabColor ? { rgbColor: toRgb(s.tabColor) } : {} }, fields: 'tabColorStyle' } })); break;
      case 'hideSheet': R(() => ({ updateSheetProperties: { properties: { sheetId: s.gid, hidden: !!op.on }, fields: 'hidden' } })); break;
      case 'gridlines': R(() => ({ updateSheetProperties: { properties: { sheetId: s.gid, gridProperties: { hideGridlines: !s.gridlines } }, fields: 'gridProperties.hideGridlines' } })); break;
      case 'addSheet': op.sh.pendingAdd = true; Q.reqs.push({ sheet: op.sh, add: true, build: () => (op.copyOf ? { duplicateSheet: { sourceSheetId: op.copyOf.gid, insertSheetIndex: GS.wb.sheets.indexOf(op.sh), newSheetName: op.sh.name } } : { addSheet: { properties: { title: op.sh.name, index: GS.wb.sheets.indexOf(op.sh) } } }) }); break;
      case 'deleteSheet': if (op.sh.gid != null) { const gid = op.sh.gid; Q.reqs.push({ build: () => ({ deleteSheet: { sheetId: gid } }) }); } break;
      case 'moveSheet': { const m = GS.wb.sheets[op.to]; Q.reqs.push({ sheet: m, build: () => ({ updateSheetProperties: { properties: { sheetId: m.gid, index: op.to }, fields: 'index' } }) }); break; }
      case 'filter': R(() => (s.filter ? { setBasicFilter: { filter: { range: gr(s.filter, s.gid), filterSpecs: Object.entries(s.filter.crit || {}).filter(([, cr]) => cr.values).map(([c, cr]) => { const all = new Set(); for (let r = s.filter.r1 + 1; r <= s.filter.r2; r++) { const cell = GS.getCell(s, r, +c); all.add(GS.formatValue(cell?.v, cell?.s?.numFmt)); } return { columnIndex: +c, filterCriteria: { hiddenValues: [...all].filter((v) => !cr.values.includes(v)) } }; }) } } } : { clearBasicFilter: { sheetId: s.gid } })); break;
      case 'cf': { const n = s.remoteCf || 0; for (let i = 0; i < n; i++) R(() => ({ deleteConditionalFormatRule: { sheetId: s.gid, index: 0 } })); s.cf.forEach((rule, i) => { const out = cfOut(rule, s.gid); if (out) R(() => ({ addConditionalFormatRule: { rule: cfOut(rule, s.gid), index: i } })); }); s.remoteCf = s.cf.filter((rule) => cfOut(rule, s.gid)).length; break; }
      case 'replay': { // undo/redo of a structural change: send the inverse (undo) or the same change again (redo)
        const o = op.op; if (!o) break;
        const markRange = (axis, at, n) => { const u = GS.used(s); for (const [k] of s.cells) { const [r, c] = k.split(':').map(Number); const i = axis === 'r' ? r : c; if (i >= at && i < at + n) { const kk = `${s.id}|${r}|${c}`; Q.dirty.set(kk, new Set(['v', 's', 'note', 'dv'])); } } void u; };
        const inv = { insertDim: 'deleteDim', deleteDim: 'insertDim', merge: 'unmerge', unmerge: 'merge' };
        if (op.undo && inv[o.t]) { onOp({ ...o, t: inv[o.t], kind: 'center', sh: s }); if (o.t === 'deleteDim') { markRange(o.axis, o.at, o.n); sealCells(); } }
        else if (op.undo && o.t === 'shiftCells') onOp({ ...o, dir: -o.dir, sh: s });
        else if (o.t === 'dimSize') { const ax = o.axis === 'r' ? s.rows : s.cols; const each = {}; (o.list || Object.keys(o.each || {}).map(Number)).forEach((i) => { each[i] = ax.size(i) || ax.def; }); onOp({ t: 'dimSize', axis: o.axis, each, sh: s }); }
        else if (o.t === 'dimHide') onOp({ ...o, on: op.undo ? !o.on : o.on, sh: s });
        else if (o.t === 'hideSheet') onOp({ ...o, on: s.hidden, sh: s });
        else onOp({ ...o, sh: s }); // state-based ops (frozen, rename, tab colour, filter, cf, gridlines) just re-send the current state
        break;
      }
      default: break;
    }
    schedule();
  }
  function schedule() { if (!isG()) return; setStatus('pending'); clearTimeout(Q.timer); Q.timer = setTimeout(flush, 700); }
  async function flush() {
    if (Q.flushing) { schedule(); return; }
    sealCells();
    if (!Q.reqs.length) { setStatus('saved'); return; }
    Q.flushing = true; setStatus('saving');
    try {
      while (Q.reqs.length) {
        // send up to (and including) the next addSheet so we learn its sheetId before using it
        const idx = Q.reqs.findIndex((x) => x.add); const batch = Q.reqs.splice(0, idx >= 0 ? idx + 1 : Q.reqs.length);
        const requests = batch.filter((x) => !x.sheet || x.add || x.sheet.gid != null).map((x) => x.build()).filter(Boolean);
        if (!requests.length) continue;
        const res = await api('POST', `${SHEETS}/${src().id}:batchUpdate`, { requests, includeSpreadsheetInResponse: false });
        (res.replies || []).forEach((rep) => { const p = rep.addSheet?.properties || rep.duplicateSheet?.properties; if (p) { const s = batch.find((x) => x.add)?.sheet; if (s) { s.gid = p.sheetId; delete s.pendingAdd; } } });
      }
      setStatus('saved'); GS.setDirty(false);
      if (Q.needsReload) { Q.needsReload = false; await GG.reload(); } else scheduleRefresh(2500);
    } catch (e) {
      setStatus('error', e.message);
      if (e.status === 403) { GS.setReadOnly(true, 'You no longer have edit access to this Google Sheet.'); Q.reqs = []; }
      else { GS.toast(`Couldn't save to Google Sheets: ${e.message}. geeSheets will try again.`, 6000); setTimeout(schedule, 5000); }
    } finally { Q.flushing = false; }
  }
  GG.flush = flush;
  GG.pending = () => Q.reqs.length + Q.dirty.size > 0 || Q.flushing;

  // ------------------------------------------------------------------ live refresh (other people's edits, Google-calculated values)
  let pollT = null; let refreshT = null; let lastVersion = null;
  function startPolling() { clearInterval(pollT); lastVersion = src()?.version || null; pollT = setInterval(poll, document.hasFocus() ? 5000 : 15000); }
  function stopPolling() { clearInterval(pollT); pollT = null; }
  GG.stopPolling = stopPolling;
  async function poll() {
    const s = src(); if (!s || (s.type !== 'google' && s.type !== 'drivefile') || !GG.ready()) { stopPolling(); return; }
    if (GG.pending() || GS.grid.editing || document.hidden) return;
    try {
      const m = await api('GET', `${DRIVE}/${s.id}?fields=version,modifiedTime,lastModifyingUser(displayName,me),capabilities(canEdit)&supportsAllDrives=true`);
      if (m.capabilities && m.capabilities.canEdit !== s.canEdit) { s.canEdit = m.capabilities.canEdit; GS.setReadOnly(!s.canEdit, s.canEdit ? '' : 'You have view-only access to this Google Sheet.'); }
      if (lastVersion && m.version !== lastVersion) {
        lastVersion = m.version;
        if (s.type === 'google') { await GG.reload({ quiet: m.lastModifyingUser?.me }); if (!m.lastModifyingUser?.me && m.lastModifyingUser?.displayName) GS.toast(`${m.lastModifyingUser.displayName} made changes. Updated.`); }
      } else lastVersion = m.version;
    } catch { /* offline: try again later */ }
  }
  function scheduleRefresh(ms) { clearTimeout(refreshT); refreshT = setTimeout(() => { if (!GG.pending() && !GS.grid.editing) GG.reload({ quiet: true }); }, ms); }
  GG.reload = async (opts = {}) => {
    const s = src(); if (!s || s.type !== 'google') return;
    try {
      const { wb } = await GG.fetchWorkbook(s.id);
      if (GG.pending() || GS.grid.editing) return; // user started typing meanwhile: try later
      const old = GS.wb; const activeGid = GS.sheet().gid;
      for (const ns of wb.sheets) { const os = old.sheets.find((x) => x.gid === ns.gid); if (os) { ns.id = os.id; ns.sel = os.sel; ns.scroll = os.scroll; ns.zoom = os.zoom; ns.objects = os.objects; ns.protected = os.protected; if (os.filter && ns.filter) ns.filter = { ...ns.filter, crit: os.filter.crit, hiddenRows: os.filter.hiddenRows }; } }
      GS.wb = wb; GS.wb.active = Math.max(0, wb.sheets.findIndex((x) => x.gid === activeGid));
      GS.wb.props = old.props;
      GS.calc.rebuild({ keepRemote: true });
      GS.clearHistory(); GS.grid.render(); GS.renderTabs?.(); GS.onSelection?.(); GS.objects?.render();
      const m = await api('GET', `${DRIVE}/${s.id}?fields=version&supportsAllDrives=true`); lastVersion = m.version;
      if (!opts.quiet) setStatus('saved');
    } catch (e) { if (!opts.quiet) GS.toast(`Couldn't refresh from Google: ${e.message}`); }
  };

  // Drive-hosted .xlsx: upload the whole file after changes
  let upT = null;
  function onOpDrive(op) { if (src()?.type !== 'drivefile' || !src().canEdit || !GG.ready()) return; if (op.t !== 'tx' && op.t !== 'undo' && op.t !== 'redo') return; setStatus('pending'); clearTimeout(upT); upT = setTimeout(uploadXlsx, 2500); }
  async function uploadXlsx() {
    try { setStatus('saving'); const buf = await GS.io.writeXlsx(); const b64 = GS.bufToDataUrl(buf, MIME_XLSX).split(',')[1]; await H().api({ method: 'PATCH', url: `${UPLOAD}/${src().id}?uploadType=media&supportsAllDrives=true`, body: { __b64: b64, __mime: MIME_XLSX } }); setStatus('saved'); GS.setDirty(false); }
    catch (e) { setStatus('error', e.message); GS.toast(`Couldn't upload to Google Drive: ${e.message}`); }
  }

  // ------------------------------------------------------------------ upload a local workbook as a new Google Sheet
  GG.saveAsGoogleSheet = async () => {
    if (!GG.ready()) { await GG.signIn(); if (!GG.ready()) return; }
    const title = await GS.prompt('Save to Google Sheets', 'Name of the new Google Sheet:', GS.file.name || 'Book1'); if (!title) return;
    GS.busy('Creating the Google Sheet…');
    try {
      const wb = GS.wb;
      const created = await api('POST', SHEETS, { properties: { title }, sheets: wb.sheets.map((s, i) => ({ properties: { title: s.name, index: i, hidden: s.hidden || undefined, gridProperties: { frozenRowCount: s.frozen.rows, frozenColumnCount: s.frozen.cols, hideGridlines: !s.gridlines, rowCount: Math.max(1000, GS.used(s).r2 + 100), columnCount: Math.max(26, GS.used(s).c2 + 5) } } })) });
      wb.sheets.forEach((s, i) => { s.gid = created.sheets[i].properties.sheetId; });
      const requests = [];
      for (const s of wb.sheets) {
        const u = GS.used(s);
        for (let r = 0; r <= u.r2; r++) { const vals = []; for (let c = 0; c <= u.c2; c++) { const cell = GS.getCell(s, r, c); const o = { userEnteredValue: valOut(cell), userEnteredFormat: styleOut(cell?.s, cell?.link) }; if (cell?.note) o.note = cell.note; const d = dvOut(cell?.dv); if (d) o.dataValidation = d; vals.push(o); } if (vals.length) requests.push({ updateCells: { start: { sheetId: s.gid, rowIndex: r, columnIndex: 0 }, rows: [{ values: vals }], fields: 'userEnteredValue,userEnteredFormat,note,dataValidation' } }); }
        for (const [c, px] of s.cols.sizes) requests.push({ updateDimensionProperties: { range: { sheetId: s.gid, dimension: 'COLUMNS', startIndex: c, endIndex: c + 1 }, properties: { pixelSize: px }, fields: 'pixelSize' } });
        for (const [r, px] of s.rows.sizes) requests.push({ updateDimensionProperties: { range: { sheetId: s.gid, dimension: 'ROWS', startIndex: r, endIndex: r + 1 }, properties: { pixelSize: px }, fields: 'pixelSize' } });
        for (const m of s.merges) requests.push({ mergeCells: { range: gr(m, s.gid), mergeType: 'MERGE_ALL' } });
        for (const rule of s.cf) { const out = cfOut(rule, s.gid); if (out) requests.push({ addConditionalFormatRule: { rule: out, index: 0 } }); }
      }
      for (let i = 0; i < requests.length; i += 400) await api('POST', `${SHEETS}/${created.spreadsheetId}:batchUpdate`, { requests: requests.slice(i, i + 400) });
      GS.source = { type: 'google', id: created.spreadsheetId, url: created.spreadsheetUrl, canEdit: true };
      GS.file = { name: title, path: null };
      GS.setDirty(false); GS.updateTitle(); GS.setAutosaveUI?.();
      rememberRecent({ id: created.spreadsheetId, name: title, mimeType: MIME_SHEET, owners: [{ me: true }] });
      startPolling(); GS.toast('Saved to Google Sheets. From now on changes save automatically.');
    } catch (e) { GS.toast(`Couldn't create the Google Sheet: ${e.message}`, 6000); }
    finally { GS.busy(); }
  };

  GS.listeners.add(onOp);
  GS.listeners.add(onOpDrive);
  window.addEventListener('focus', () => { if (pollT) { stopPolling(); startPolling(); poll(); } });
  window.addEventListener('blur', () => { if (pollT) { stopPolling(); startPolling(); } });
  GG.startPolling = startPolling;
  GG._test = { styleIn, styleOut, valOut, dvIn, dvOut, cfIn, cfOut };
})(window.GS);
