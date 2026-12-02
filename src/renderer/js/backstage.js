'use strict';
/* geeSheets — File menu (backstage): Home, New, Open, Info, Save, Print, Export, Account, Options */
(function (GS) {
  const { $, esc, ic } = GS;
  const G = () => GS.google;
  const relDate = (t) => {
    const d = new Date(t), now = new Date(); const diff = (now - d) / 1000;
    if (diff < 60) return 'Just now'; if (diff < 3600) return `${Math.floor(diff / 60)}m ago`; if (diff < 86400 && d.getDate() === now.getDate()) return `${Math.floor(diff / 3600)}h ago`;
    const y = new Date(now); y.setDate(now.getDate() - 1); if (d.toDateString() === y.toDateString()) return `Yesterday at ${d.toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit' })}`;
    if (d.getFullYear() === now.getFullYear()) return d.toLocaleDateString(undefined, { day: 'numeric', month: 'long' });
    return d.toLocaleDateString();
  };
  const GOOGLE_G = '<svg viewBox="0 0 48 48"><path fill="#FFC107" d="M43.6 20.5H42V20H24v8h11.3C33.7 32.7 29.2 36 24 36c-6.6 0-12-5.4-12-12s5.4-12 12-12c3.1 0 5.8 1.2 7.9 3.1l5.7-5.7C34 6.1 29.3 4 24 4 12.9 4 4 12.9 4 24s8.9 20 20 20 20-8.9 20-20c0-1.3-.1-2.4-.4-3.5z"/><path fill="#FF3D00" d="M6.3 14.7l6.6 4.8C14.7 15.1 19 12 24 12c3.1 0 5.8 1.2 7.9 3.1l5.7-5.7C34 6.1 29.3 4 24 4 16.3 4 9.7 8.3 6.3 14.7z"/><path fill="#4CAF50" d="M24 44c5.2 0 9.9-2 13.4-5.2l-6.2-5.2C29.2 35.1 26.7 36 24 36c-5.2 0-9.6-3.3-11.3-7.9l-6.5 5C9.5 39.6 16.2 44 24 44z"/><path fill="#1976D2" d="M43.6 20.5H42V20H24v8h11.3c-.8 2.2-2.2 4.2-4.1 5.6l6.2 5.2C37 38.2 44 33 44 24c0-1.3-.1-2.4-.4-3.5z"/></svg>';
  const fileIcon = (kind) => (kind === 'google' ? `<span class="gs-ico g">${ic('grid_on')}</span>` : kind === 'csv' ? `<span class="gs-ico c">${ic('description')}</span>` : `<span class="gs-ico x">${ic('table_view')}</span>`);

  GS.showBackstage = async (page = 'home', start = false) => {
    const bs = $('#backstage'); if (GS.grid.editing) GS.grid.commit();
    clearTimeout(GS._bsT); bs.classList.remove('leaving', 'hidden'); bs.classList.toggle('start', start);
    const nav = start ? [['home', 'home', 'Home'], ['new', 'add_circle', 'New'], ['open', 'folder_open', 'Open']]
      : [['back', 'arrow_back', ''], ['home', 'home', 'Home'], ['new', 'add_circle', 'New'], ['open', 'folder_open', 'Open'], '-', ['info', 'info', 'Info'], ['save', 'save', 'Save'], ['saveas', 'save_as', 'Save As'], ['print', 'print', 'Print'], ['share', 'share', 'Share'], ['export', 'ios_share', 'Export'], ['close', 'close', 'Close']];
    bs.innerHTML = `<aside class="bs-nav">${nav.map((n) => (n === '-' ? '<div class="bs-sep"></div>' : `<button class="bs-i${n[0] === page ? ' on' : ''}${n[0] === 'back' ? ' back' : ''}" data-p="${n[0]}" title="${n[2] || 'Back'}">${ic(n[1])}<span>${n[2]}</span></button>`)).join('')}<span class="grow"></span><button class="bs-i${page === 'account' ? ' on' : ''}" data-p="account">${ic('person')}<span>Account</span></button><button class="bs-i${page === 'options' ? ' on' : ''}" data-p="options">${ic('tune')}<span>Options</span></button></aside><main class="bs-main"></main>`;
    bs.querySelectorAll('.bs-i').forEach((b) => { b.onclick = () => go(b.dataset.p, start); });
    await render(page, start);
  };
  GS.hideBackstage = () => { const bs = $('#backstage'); if (bs.classList.contains('hidden') || bs.classList.contains('leaving')) return; bs.classList.add('leaving'); GS._bsT = setTimeout(() => { bs.classList.add('hidden'); bs.classList.remove('leaving'); GS.grid.focus(); GS.grid.render(); }, 190); };
  GS.backstageOpen = () => !$('#backstage').classList.contains('hidden');
  async function go(p, start) {
    if (p === 'back') { GS.hideBackstage(); return; }
    if (p === 'save') { GS.hideBackstage(); await GS.cmd.save(); return; }
    if (p === 'saveas' && !start) { GS.showBackstage('saveas', start); return; }
    if (p === 'close') { if (GS.dirty && !(await GS.saveGuard())) return; GS.cmd.closeWorkbook(); return; }
    GS.showBackstage(p, start);
  }

  async function render(page, start) {
    const m = $('#backstage .bs-main');
    if (page === 'home' || page === 'new') {
      const tpls = page === 'new' ? GS.TEMPLATES : GS.TEMPLATES.slice(0, 7);
      const hour = new Date().getHours();
      m.innerHTML = `<h1>${page === 'home' ? (hour < 12 ? 'Good morning' : hour < 18 ? 'Good afternoon' : 'Good evening') : 'New'}</h1><div class="bs-sec"><h2>${ic('expand_more')} New</h2><a class="more" data-x="more">More templates ${ic('arrow_forward')}</a></div>
        <div class="tpl-row">${tpls.map((t, i) => `<div class="tpl${i === 0 ? ' blank' : ''}" data-t="${t.id}"><div class="tpl-img"><img src="${GS.templateThumb(t)}" style="width:100%;height:100%" alt=""></div><span>${esc(t.name)}</span></div>`).join('')}</div>
        ${page === 'home' ? `<div class="bs-filter"><button class="pill on" data-f="recent">Recent</button><button class="pill" data-f="starred">Favorites</button><button class="pill" data-f="shared">Shared with Me</button><span class="grow"></span><div class="bs-search">${ic('search')}<input id="bsSearch" placeholder="Search for a file"></div></div>
        <div class="rec-head"><span>Name</span><span>Date modified</span></div><div class="rec-list" id="recList"><p class="muted pad">Loading…</p></div><a class="more" data-x="openall" style="float:right;margin-top:10px">More workbooks ${ic('arrow_forward')}</a>` : ''}`;
      m.querySelectorAll('.tpl').forEach((el) => { el.onclick = () => GS.cmd.newBook(el.dataset.t); });
      m.querySelector('[data-x="more"]').onclick = () => GS.showBackstage('new', start);
      if (page === 'home') {
        m.querySelector('[data-x="openall"]').onclick = () => GS.showBackstage('open', start);
        let filter = 'recent';
        const draw = async () => {
          const q = m.querySelector('#bsSearch').value.toLowerCase(); const list = m.querySelector('#recList');
          const items = await listFor(filter, q);
          list.innerHTML = items.length ? items.map((r, i) => `<div class="rec" data-i="${i}" title="${esc(r.title || '')}">${fileIcon(r.kind)}<div class="rn"><b>${esc(r.name)}${r.kind === 'google' ? '<span class="badge">Google Sheets</span>' : ''}</b><small>${esc(r.where || '')}</small></div><span class="rd">${r.time ? relDate(r.time) : ''}</span>${r.local ? `<button class="rx" title="Remove from list">${ic('close')}</button>` : ''}</div>`).join('') : `<p class="muted pad">${filter === 'shared' ? (G().ready() ? 'Nothing has been shared with you yet.' : 'Sign in with Google (File > Account) to see spreadsheets shared with you.') : filter === 'starred' ? (G().ready() ? 'Star spreadsheets in Google Drive to see them here.' : 'Sign in with Google to see your starred spreadsheets.') : 'Workbooks you open or save will show up here.'}</p>`;
          list.querySelectorAll('.rec').forEach((el) => { const it = items[+el.dataset.i]; el.onclick = (e) => { if (e.target.closest('.rx')) { window.host.removeRecent(it.path).then(draw); return; } it.open(); }; });
        };
        m.querySelectorAll('.pill').forEach((p) => { p.onclick = () => { m.querySelectorAll('.pill').forEach((x) => x.classList.toggle('on', x === p)); filter = p.dataset.f; draw(); }; });
        let t; m.querySelector('#bsSearch').oninput = () => { clearTimeout(t); t = setTimeout(draw, 250); };
        draw();
      }
    } else if (page === 'open') {
      const srcs = [['recent', 'schedule', 'Recent'], ['gdrive', 'cloud', 'Google Drive'], ['shared', 'group', 'Shared with Me'], ['pc', 'computer', 'This PC'], ['browse', 'folder_open', 'Browse']];
      m.innerHTML = `<h1>Open</h1><div class="open-grid"><div class="open-src">${srcs.map(([k, i, l]) => `<button class="src${k === 'recent' ? ' on' : ''}" data-s="${k}">${ic(i)} ${l}</button>`).join('')}</div><div style="flex:1"><div class="bs-search" style="width:100%;margin-bottom:10px">${ic('search')}<input id="opSearch" placeholder="Search"></div><div class="rec-list" id="opList"></div></div></div>`;
      let srcK = 'recent';
      const draw = async () => {
        const list = m.querySelector('#opList'); const q = m.querySelector('#opSearch').value.toLowerCase();
        if (srcK === 'browse') { GS.cmd.open(); srcK = 'recent'; m.querySelectorAll('.src').forEach((x) => x.classList.toggle('on', x.dataset.s === 'recent')); }
        list.innerHTML = '<p class="muted pad">Loading…</p>';
        if ((srcK === 'gdrive' || srcK === 'shared') && !G().ready()) { list.innerHTML = signInCard(); wireSignIn(list, draw); return; }
        const items = await listFor(srcK === 'gdrive' ? 'mine' : srcK === 'pc' ? 'local' : srcK, q);
        list.innerHTML = items.length ? items.map((r, i) => `<div class="rec" data-i="${i}">${fileIcon(r.kind)}<div class="rn"><b>${esc(r.name)}</b><small>${esc(r.where || '')}</small></div><span class="rd">${r.time ? relDate(r.time) : ''}</span></div>`).join('') : '<p class="muted pad">No workbooks here yet.</p>';
        list.querySelectorAll('.rec').forEach((el) => { el.onclick = () => items[+el.dataset.i].open(); });
      };
      m.querySelectorAll('.src').forEach((b) => { b.onclick = () => { m.querySelectorAll('.src').forEach((x) => x.classList.toggle('on', x === b)); srcK = b.dataset.s; draw(); }; });
      let t; m.querySelector('#opSearch').oninput = () => { clearTimeout(t); t = setTimeout(draw, 300); };
      draw();
    } else if (page === 'info') {
      const s = GS.source; const u = GS.used(GS.sheet());
      m.innerHTML = `<h1>Info</h1><div class="info-grid"><div><h3>${esc(GS.file.name)}</h3><p class="muted">${esc(s?.type === 'google' ? 'Google Sheets · saved automatically to your Google Drive' : s?.type === 'drivefile' ? 'Excel file in Google Drive · uploaded automatically' : GS.file.path || 'Not saved yet')}</p>
        ${s?.type === 'google' ? `<div class="info-card">${ic('cloud_done')}<div><b>Google Sheets</b><p class="muted">${s.canEdit ? 'You can edit this spreadsheet. Changes from other people appear within a few seconds.' : 'You have view-only access.'}</p><button class="btn sm" id="openWeb">Open in browser</button> <button class="btn sm" id="reloadG">Refresh now</button></div></div>` : ''}
        <div class="info-card">${ic('lock')}<div><b>Protect Workbook</b><p class="muted">${GS.sheet().protected ? 'This sheet is protected.' : 'Control what types of changes people can make to this workbook.'}</p><button class="btn sm" id="prot">${GS.sheet().protected ? 'Unprotect Sheet' : 'Protect Current Sheet'}</button></div></div>
        <div class="info-card">${ic('fact_check')}<div><b>Inspect Workbook</b><p class="muted">This workbook contains: ${GS.wb.sheets.length} sheet(s)${Object.keys(GS.wb.names).length ? ', defined names' : ''}${GS.wb.sheets.some((x) => x.cells.size && [...x.cells.values()].some((c) => c.note)) ? ', notes' : ''}${GS.wb.sheets.some((x) => x.hidden) ? ', hidden sheets' : ''}.</p><button class="btn sm" id="a11y">Check Accessibility</button></div></div></div>
        <div class="props"><h3>Properties</h3><table><tr><td>Size</td><td>${GS.file.size ? `${Math.round(GS.file.size / 1024)}KB` : 'Not saved yet'}</td></tr><tr><td>Title</td><td><input id="pT" value="${esc(GS.wb.props.title)}" placeholder="Add a title"></td></tr><tr><td>Author</td><td><input id="pA" value="${esc(GS.wb.props.author)}" placeholder="Add an author"></td></tr><tr><td>Sheets</td><td>${GS.wb.sheets.length}</td></tr><tr><td>Used range</td><td>${u.r2 >= 0 ? `A1:${GS.addr(u.r2, u.c2)}` : '(empty)'}</td></tr></table></div></div>`;
      m.querySelector('#openWeb')?.addEventListener('click', () => window.host.openExternal(s.url || `https://docs.google.com/spreadsheets/d/${s.id}/edit`));
      m.querySelector('#reloadG')?.addEventListener('click', () => { GS.hideBackstage(); G().reload(); });
      m.querySelector('#prot').onclick = () => { GS.ops.protectSheet(); render(page); };
      m.querySelector('#a11y').onclick = () => { GS.hideBackstage(); GS.cmd.accessibility(); };
      m.querySelector('#pT').onchange = (e) => { GS.wb.props.title = e.target.value; GS.setDirty(true); };
      m.querySelector('#pA').onchange = (e) => { GS.wb.props.author = e.target.value; GS.setDirty(true); };
    } else if (page === 'saveas') {
      const opts = [['xlsx', 'table_view', 'Excel Workbook (*.xlsx)', 'Opens in Excel, Google Sheets and geeSheets.'], ['csv', 'description', 'CSV UTF-8 (Comma delimited) (*.csv)', 'Saves only the current sheet, values only.'], ['ods', 'description', 'OpenDocument Spreadsheet (*.ods)', 'For LibreOffice and OpenOffice.'], ['xls', 'table_view', 'Excel 97-2003 Workbook (*.xls)', 'For very old versions of Excel. Formatting is limited.'], ['google', 'cloud_upload', 'Google Sheets', 'Creates a new Google Sheet in your Drive and keeps it in sync.']];
      m.innerHTML = `<h1>Save As</h1><div class="exp-list">${opts.map(([k, i, t, d]) => `<div class="exp" data-x="${k}">${ic(i)}<div><b>${esc(t)}</b><p class="muted">${esc(d)}</p></div></div>`).join('')}</div>`;
      m.querySelectorAll('.exp').forEach((e) => { e.onclick = () => { GS.hideBackstage(); if (e.dataset.x === 'google') G().saveAsGoogleSheet(); else GS.cmd.saveAs(e.dataset.x); }; });
    } else if (page === 'print') {
      const s = GS.sheet();
      m.innerHTML = `<h1>Print</h1><div class="print-opts"><button class="btn primary big" id="doPrint">${ic('print')} Print</button><button class="btn big" id="doPdf">${ic('picture_as_pdf')} Save as PDF</button><label class="fl">What to print<select id="prWhat"><option value="sheet">Print Active Sheet</option><option value="book">Print Entire Workbook</option><option value="sel">Print Selection</option></select></label><label class="fl">Orientation<select id="prO"><option value="portrait" ${s.page.orient === 'portrait' ? 'selected' : ''}>Portrait</option><option value="landscape" ${s.page.orient === 'landscape' ? 'selected' : ''}>Landscape</option></select></label><label class="fl">Paper<select id="prS">${['A4', 'A3', 'A5', 'Letter', 'Legal'].map((p) => `<option ${s.page.size === p ? 'selected' : ''}>${p}</option>`).join('')}</select></label><label class="chk"><input type="checkbox" id="prFit" ${s.page.fit ? 'checked' : ''}> Fit sheet on one page</label><label class="chk"><input type="checkbox" id="prGrid" ${s.page.printGridlines ? 'checked' : ''}> Print gridlines</label></div><div class="print-prev" id="prPrev"></div>`;
      const opts = () => ({ what: m.querySelector('#prWhat').value, orient: m.querySelector('#prO').value, size: m.querySelector('#prS').value, fit: m.querySelector('#prFit').checked, grid: m.querySelector('#prGrid').checked });
      const prev = () => { m.querySelector('#prPrev').innerHTML = `<div style="background:#fff;box-shadow:0 2px 8px rgba(0,0,0,.2);padding:24px;max-width:640px;max-height:70vh;overflow:auto;transform-origin:0 0">${GS.cmd.printHtml(opts())}</div>`; };
      m.querySelectorAll('select,input').forEach((x) => { x.onchange = prev; }); prev();
      m.querySelector('#doPrint').onclick = () => { GS.hideBackstage(); GS.cmd.print(opts()); };
      m.querySelector('#doPdf').onclick = () => { GS.hideBackstage(); GS.cmd.exportPdf(opts()); };
    } else if (page === 'share') {
      const s = GS.source;
      m.innerHTML = `<h1>Share</h1>${s?.type === 'google' ? `<div class="g-card">${ic('group')}<div><b>Share with people</b><p class="muted">Sharing settings for Google Sheets are managed by Google. Open this spreadsheet in the browser and use its Share button to invite people.</p><button class="btn primary" id="shWeb">Open sharing in Google Sheets</button> <button class="btn" id="shCopy">Copy link</button></div></div>` : `<div class="g-card">${ic('cloud_upload')}<div><b>Share with others</b><p class="muted">To work on this workbook with other people, save it to Google Sheets first. Everyone then sees changes live.</p><button class="btn primary" id="shUp">Save to Google Sheets</button></div></div>`}<div class="g-card">${ic('picture_as_pdf')}<div><b>Send a copy</b><p class="muted">Export a PDF or an .xlsx copy to attach to an email.</p><button class="btn" id="shPdf">Export PDF</button> <button class="btn" id="shX">Save a copy (.xlsx)</button></div></div>`;
      m.querySelector('#shWeb')?.addEventListener('click', () => window.host.openExternal(`https://docs.google.com/spreadsheets/d/${s.id}/edit?usp=sharing`));
      m.querySelector('#shCopy')?.addEventListener('click', () => { navigator.clipboard.writeText(`https://docs.google.com/spreadsheets/d/${s.id}/edit`); GS.toast('Link copied'); });
      m.querySelector('#shUp')?.addEventListener('click', () => { GS.hideBackstage(); G().saveAsGoogleSheet(); });
      m.querySelector('#shPdf').onclick = () => { GS.hideBackstage(); GS.cmd.exportPdf({}); };
      m.querySelector('#shX').onclick = () => { GS.hideBackstage(); GS.cmd.saveAs('xlsx'); };
    } else if (page === 'export') {
      m.innerHTML = `<h1>Export</h1><div class="exp-list">${[['pdf', 'picture_as_pdf', 'Create PDF/XPS Document', 'Preserves layout and formatting. The file can\'t be easily changed.'], ['xlsx', 'table_view', 'Excel Workbook (.xlsx)', 'Save a copy that opens in Excel and other apps.'], ['csv', 'description', 'CSV (Comma delimited)', 'Current sheet, values only.'], ['tsv', 'notes', 'Text (Tab delimited)', 'Current sheet, values only.'], ['html', 'html', 'Web Page (.html)', 'Current sheet as a table.'], ['google', 'cloud_upload', 'Google Sheets', 'Create a Google Sheet from this workbook.']].map(([k, i, t, d]) => `<div class="exp" data-x="${k}">${ic(i)}<div><b>${t}</b><p class="muted">${d}</p></div></div>`).join('')}</div>`;
      m.querySelectorAll('.exp').forEach((e) => { e.onclick = () => { GS.hideBackstage(); const k = e.dataset.x; if (k === 'pdf') GS.cmd.exportPdf({}); else if (k === 'google') G().saveAsGoogleSheet(); else GS.cmd.saveAs(k, true); }; });
    } else if (page === 'account') {
      await G().refreshStatus();
      m.innerHTML = `<h1>Account</h1><div class="acct-grid"><div>${googleSection()}
        <h3>Your name</h3><input id="acName" value="${esc(localStorage.getItem('gs-author') || '')}" placeholder="Shown as the author of workbooks and notes" style="width:320px">
        <h3>Office Background</h3><select id="acBg">${['None', 'Stars', 'Circles', 'Waves', 'Geometry'].map((b) => `<option ${(localStorage.getItem('gs-bg') || 'Stars') === b ? 'selected' : ''}>${b}</option>`).join('')}</select>
        <h3>Office Theme</h3><select id="acTheme">${['Colorful', 'White', 'Dark Gray', 'Black', 'Use system setting'].map((b) => `<option ${(localStorage.getItem('gs-theme') || 'Colorful') === b ? 'selected' : ''}>${b}</option>`).join('')}</select></div>
        <div><h3>Product Information</h3><div class="prod"><img src="logo.png" width="48"><div><b style="font-size:22px">geeSheets</b><p class="muted">Part of the gee apps: geeMail, geePresent, geeWrite and geeSheets.</p></div></div><div class="info-card">${ic('info')}<div><b>About geeSheets</b><p class="muted">Version 1.0 · Opens and saves .xlsx, .xls, .csv and .ods, and syncs with Google Sheets.</p></div></div></div></div>`;
      wireGoogle(m, () => render(page, start));
      m.querySelector('#acName').onchange = (e) => { localStorage.setItem('gs-author', e.target.value); if (!GS.wb.props.author) GS.wb.props.author = e.target.value; };
      m.querySelector('#acBg').onchange = (e) => { localStorage.setItem('gs-bg', e.target.value); GS.applyChrome(); };
      m.querySelector('#acTheme').onchange = (e) => { localStorage.setItem('gs-theme', e.target.value); GS.applyChrome(); };
    } else if (page === 'options') {
      m.innerHTML = `<h1>Options</h1><h3>Calculation</h3><label class="chk"><input type="checkbox" id="oCalc" ${GS.calc.auto ? 'checked' : ''}> Calculate formulas automatically</label><h3>Editing</h3><label class="chk"><input type="checkbox" id="oEnter" ${localStorage.getItem('gs-enter') !== 'right' ? 'checked' : ''}> After pressing Enter, move selection down (unchecked: right)</label><label class="chk"><input type="checkbox" id="oAuto" ${GS.autosave ? 'checked' : ''}> AutoSave files that have been saved before</label><h3>Google Sheets</h3><p class="muted">Changes to Google Sheets are always saved automatically. Edits from other people are checked every 5 seconds while geeSheets is in front.</p>`;
      m.querySelector('#oCalc').onchange = (e) => { GS.calc.auto = e.target.checked; if (GS.calc.auto) { GS.calc.recalcAll(); GS.grid.render(); } };
      m.querySelector('#oEnter').onchange = (e) => localStorage.setItem('gs-enter', e.target.checked ? 'down' : 'right');
      m.querySelector('#oAuto').onchange = (e) => GS.setAutosave(e.target.checked);
    }
  }

  // ------------------------------------------------------------------ lists (local + Google)
  async function listFor(kind, q = '') {
    const out = [];
    const match = (n) => !q || n.toLowerCase().includes(q);
    if (kind === 'recent' || kind === 'local') {
      const local = window.host?.recent ? await window.host.recent() : [];
      local.filter((r) => match(r.name)).forEach((r) => out.push({ name: r.name, where: r.dir, time: r.time, kind: /\.(csv|tsv|txt)$/i.test(r.name) ? 'csv' : 'xlsx', local: true, path: r.path, open: () => GS.cmd.openRecent(r.path) }));
      if (kind === 'recent') G().localRecent().filter((r) => match(r.name)).forEach((r) => out.push({ name: r.name, where: r.owner === 'me' ? 'Google Drive · My Drive' : `Google Drive · Shared by ${r.owner || 'someone'}`, time: r.time, kind: r.mimeType === 'application/vnd.google-apps.spreadsheet' ? 'google' : 'xlsx', open: () => G().open(r) }));
      out.sort((a, b) => (b.time || 0) - (a.time || 0));
      return out;
    }
    if (!G().ready()) return [];
    try {
      const files = await G().list(kind, q);
      files.forEach((f) => out.push({ name: f.name, where: f.owners?.[0]?.me ? 'My Drive' : `Shared by ${f.owners?.[0]?.displayName || 'someone'}`, time: Date.parse(kind === 'shared' ? f.sharedWithMeTime || f.modifiedTime : f.modifiedTime), kind: f.mimeType === 'application/vnd.google-apps.spreadsheet' ? 'google' : 'xlsx', open: () => G().open(f) }));
    } catch (e) { GS.toast(`Couldn't load your Google Drive files: ${e.message}`); }
    return out;
  }

  // ------------------------------------------------------------------ Google account section
  const signInCard = () => `<div class="g-card">${GOOGLE_G.replace('<svg', '<svg width="40" height="40"')}<div><b>Connect your Google account</b><p class="muted">See and edit your Google Sheets, including ones shared with you. Changes save to Google automatically.</p><button class="btn google" data-g="signin">${GOOGLE_G}Sign in with Google</button></div></div>`;
  function wireSignIn(root, after) { root.querySelector('[data-g="signin"]')?.addEventListener('click', async () => { if (!G().state.configured) { GS.showBackstage('account'); return; } await G().signIn(); after?.(); }); }
  function googleSection() {
    const st = G().state;
    if (st.signedIn) return `<h3>Google account</h3><div class="g-card">${st.user?.picture ? `<img class="pic" src="${esc(st.user.picture)}" referrerpolicy="no-referrer" alt="">` : `<span class="gpic">${esc((st.user?.name || st.user?.email || '?')[0].toUpperCase())}</span>`}<div style="flex:1"><b>${esc(st.user?.name || '')}</b><p class="muted">${esc(st.user?.email || '')}</p><p class="muted">Connected services: Google Sheets, Google Drive</p></div><button class="btn" data-g="signout">Sign out</button></div>`;
    if (st.configured) return `<h3>Google account</h3>${signInCard()}<p class="muted">OAuth client: ${esc(st.clientId || '')} · <a class="more" data-g="reset">Use a different client</a></p>`;
    return `<h3>Google account</h3><div class="g-card">${GOOGLE_G.replace('<svg', '<svg width="40" height="40"')}<div><b>Set up Google sign-in (one time, about 5 minutes)</b><p class="muted">Google only lets apps sign in with their own OAuth client ID. Create a free one for geeSheets:</p></div></div>
      <ol class="g-steps">
        <li>Open the <a class="more" data-g="console">Google Cloud Console</a> and create a project (any name, for example <code>geeSheets</code>).</li>
        <li>Enable the <a class="more" data-g="sheetsapi">Google Sheets API</a> and the <a class="more" data-g="driveapi">Google Drive API</a> for that project.</li>
        <li>Under <b>Google Auth Platform</b> (OAuth consent screen), choose <b>External</b>, fill in the app name and your email, and add yourself under <b>Test users</b>.</li>
        <li>Go to <a class="more" data-g="creds">Clients</a> → <b>Create client</b> → Application type <b>Desktop app</b> → Create, then <b>Download JSON</b>.</li>
        <li>Click <b>Import client file</b> below and pick the downloaded file.</li>
      </ol>
      <button class="btn primary" data-g="import">${ic('upload_file')} Import client file…</button> <button class="btn" data-g="manual">Enter client ID manually</button>
      <p class="muted" style="max-width:640px">Your Google password is entered only on Google's own page in your browser. geeSheets stores the sign-in token encrypted on this computer and talks only to Google's Sheets and Drive APIs.</p>`;
  }
  function wireGoogle(m, rerender) {
    const ext = (u) => window.host.openExternal(u);
    m.querySelector('[data-g="console"]')?.addEventListener('click', () => ext('https://console.cloud.google.com/projectcreate'));
    m.querySelector('[data-g="sheetsapi"]')?.addEventListener('click', () => ext('https://console.cloud.google.com/apis/library/sheets.googleapis.com'));
    m.querySelector('[data-g="driveapi"]')?.addEventListener('click', () => ext('https://console.cloud.google.com/apis/library/drive.googleapis.com'));
    m.querySelector('[data-g="creds"]')?.addEventListener('click', () => ext('https://console.cloud.google.com/auth/clients'));
    m.querySelector('[data-g="import"]')?.addEventListener('click', async () => { const json = await window.host.google.pickClientFile(); if (!json) return; try { await window.host.google.setClient({ json }); GS.toast('Google client imported. Now sign in.'); rerender(); } catch (e) { GS.toast(e.message, 6000); } });
    m.querySelector('[data-g="manual"]')?.addEventListener('click', async () => { const r = await GS.dialog('Google OAuth client', '<label class="fl">Client ID<input id="gcId" placeholder="….apps.googleusercontent.com"></label><label class="fl">Client secret<input id="gcSec" type="password"></label>', [{ label: 'Save', primary: true, run: (sc) => ({ clientId: sc.querySelector('#gcId').value.trim(), clientSecret: sc.querySelector('#gcSec').value.trim() }) }, { label: 'Cancel', value: null }]); if (!r) return; try { await window.host.google.setClient(r); rerender(); } catch (e) { GS.toast(e.message, 6000); } });
    m.querySelector('[data-g="reset"]')?.addEventListener('click', async () => { if (await GS.confirm('Google client', 'Remove the saved OAuth client and sign out?', 'Remove')) { await window.host.google.clearClient(); await G().refreshStatus(); rerender(); } });
    m.querySelector('[data-g="signout"]')?.addEventListener('click', async () => { await G().signOut(); rerender(); });
    wireSignIn(m, rerender);
  }

  // ------------------------------------------------------------------ chrome (title bar art + theme), shared with the other gee apps
  const BG = {
    Stars: '<path d="M30 8l4 9 10 1-7 7 2 10-9-5-9 5 2-10-7-7 10-1z"/><path d="M120 18l3 6 7 1-5 5 1 7-6-3-6 3 1-7-5-5 7-1z" opacity=".7"/><path d="M200 4l5 11 12 1-9 8 3 12-11-6-11 6 3-12-9-8 12-1z" opacity=".8"/><path d="M280 22l3 6 7 1-5 5 1 7-6-3-6 3 1-7-5-5 7-1z" opacity=".6"/>',
    Circles: '<circle cx="30" cy="20" r="18"/><circle cx="110" cy="40" r="26" opacity=".7"/><circle cx="200" cy="10" r="22" opacity=".8"/><circle cx="270" cy="34" r="14" opacity=".6"/>',
    Waves: '<path d="M0 30 Q40 10 80 30 T160 30 T240 30 T320 30" fill="none" stroke-width="6"/><path d="M0 44 Q40 24 80 44 T160 44 T240 44 T320 44" fill="none" stroke-width="4" opacity=".6"/>',
    Geometry: '<polygon points="20,40 40,5 60,40"/><rect x="100" y="8" width="30" height="30" transform="rotate(20 115 23)" opacity=".7"/><polygon points="190,10 220,10 235,36 205,48 180,36" opacity=".8"/><polygon points="270,40 290,8 310,40" opacity=".6"/>',
  };
  GS.applyChrome = () => {
    const bg = localStorage.getItem('gs-bg') || 'Stars';
    const art = BG[bg] ? `url("data:image/svg+xml,${encodeURIComponent(`<svg xmlns="http://www.w3.org/2000/svg" width="320" height="48" fill="rgba(255,255,255,.13)" stroke="rgba(255,255,255,.13)">${BG[bg]}</svg>`)}")` : 'none';
    document.documentElement.style.setProperty('--tb-art', art);
    const th = localStorage.getItem('gs-theme') || 'Colorful';
    const dark = th === 'Black' || th === 'Dark Gray' || (th === 'Use system setting' && matchMedia('(prefers-color-scheme: dark)').matches);
    document.body.classList.toggle('dark-ui', dark);
  };
})(window.GS);
