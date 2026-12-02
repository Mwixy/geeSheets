'use strict';
/* geeSheets — floating objects: pictures, charts, text boxes */
(function (GS) {
  const { $, ic, esc } = GS;
  const OB = GS.objects = { selected: null };
  const sh = () => GS.sheet();
  const z = () => GS.grid.zoom();
  const charts = new Map(); // id -> Chart instance
  const PALETTE = ['#156082', '#E97132', '#196B24', '#0F9ED5', '#A02B93', '#4EA72E', '#7F7F7F', '#FFC000'];

  const pos = (o) => ({ x: GS.grid.colX(o.anchor.c) + (o.anchor.dx || 0) * z(), y: GS.grid.rowY(o.anchor.r) + (o.anchor.dy || 0) * z() });
  OB.layout = () => {
    const layer = $('#objLayer'); if (!layer) return;
    for (const el of layer.children) {
      const o = sh().objects.find((x) => x.id === el.dataset.id); if (!o) continue;
      const p = pos(o); el.style.left = `${p.x}px`; el.style.top = `${p.y}px`; el.style.width = `${o.w * z()}px`; el.style.height = `${o.h * z()}px`;
    }
  };
  OB.render = () => {
    const layer = $('#objLayer'); if (!layer) return;
    charts.forEach((c) => c.destroy()); charts.clear(); layer.innerHTML = '';
    for (const o of sh().objects) {
      const el = document.createElement('div'); el.className = `sobj ${o.type}${OB.selected === o.id ? ' sel' : ''}`; el.dataset.id = o.id;
      if (o.type === 'image') el.innerHTML = `<img src="${o.src}" alt="">`;
      else if (o.type === 'textbox') { el.innerHTML = `<div class="tbx" style="padding:6px 8px;height:100%;font:${GS.grid.fontOf(o.style, 1)};color:${o.style?.font?.color || '#000'};background:${o.fill || '#fff'};border:1px solid ${o.border || '#7f7f7f'};white-space:pre-wrap;overflow:hidden">${esc(o.text || '')}</div>`; }
      else if (o.type === 'chart') { const cv = document.createElement('canvas'); el.appendChild(cv); requestAnimationFrame(() => drawChart(o, cv)); }
      if (OB.selected === o.id) el.insertAdjacentHTML('beforeend', ['nw', 'ne', 'sw', 'se', 'n', 's', 'e', 'w'].map((h) => `<i class="hd h-${h}" data-h="${h}"></i>`).join(''));
      bind(el, o); layer.appendChild(el);
    }
    OB.layout();
  };

  // ------------------------------------------------------------------ charts
  function chartData(o) {
    const s = GS.wb.sheets.find((x) => x.id === o.chart.sid) || sh(); const g = GS.parseRange(o.chart.range); if (!g) return { labels: [], datasets: [] };
    const cell = (r, c) => GS.getCell(s, r, c); const txt = (r, c) => GS.formatValue(cell(r, c)?.v, cell(r, c)?.s?.numFmt);
    const headerRow = g.r2 > g.r1 && [...Array(g.c2 - g.c1 + 1).keys()].some((i) => typeof cell(g.r1, g.c1 + i)?.v === 'string');
    const labelCol = g.c2 > g.c1 && [...Array(g.r2 - g.r1 + 1).keys()].slice(headerRow ? 1 : 0).some((i) => typeof cell(g.r1 + i, g.c1)?.v === 'string' || GS.isDateFmt(cell(g.r1 + i, g.c1)?.s?.numFmt));
    const r0 = headerRow ? g.r1 + 1 : g.r1, c0 = labelCol ? g.c1 + 1 : g.c1;
    const byRow = o.chart.byRow;
    const labels = []; const datasets = [];
    if (!byRow) {
      for (let r = r0; r <= g.r2; r++) labels.push(labelCol ? txt(r, g.c1) : String(r - r0 + 1));
      for (let c = c0; c <= g.c2; c++) datasets.push({ label: headerRow ? txt(g.r1, c) : `Series${c - c0 + 1}`, data: labels.map((_, i) => num(cell(r0 + i, c)?.v)) });
    } else {
      for (let c = c0; c <= g.c2; c++) labels.push(headerRow ? txt(g.r1, c) : String(c - c0 + 1));
      for (let r = r0; r <= g.r2; r++) datasets.push({ label: labelCol ? txt(r, g.c1) : `Series${r - r0 + 1}`, data: labels.map((_, i) => num(cell(r, c0 + i)?.v)) });
    }
    return { labels, datasets };
  }
  const num = (v) => (typeof v === 'number' ? v : typeof v === 'boolean' ? +v : Number.isFinite(+v) && v !== '' && v != null ? +v : null);
  function chartConfig(o, anim = true) {
    const { labels, datasets } = chartData(o); const kind = o.chart.kind;
    const pie = kind === 'pie' || kind === 'doughnut';
    datasets.forEach((d, i) => {
      const col = PALETTE[i % PALETTE.length];
      if (pie) { d.backgroundColor = labels.map((_, j) => PALETTE[j % PALETTE.length]); d.borderColor = '#fff'; }
      else { d.backgroundColor = kind === 'area' ? `${col}55` : col; d.borderColor = col; d.borderWidth = kind === 'line' || kind === 'area' || kind === 'scatter' ? 2 : 0; d.fill = kind === 'area'; d.tension = 0; d.pointRadius = kind === 'scatter' ? 4 : kind === 'line' ? 2 : 0; if (kind === 'scatter') d.showLine = false; }
    });
    const type = { column: 'bar', bar: 'bar', line: 'line', area: 'line', pie: 'pie', doughnut: 'doughnut', scatter: 'line', radar: 'radar', stacked: 'bar' }[kind] || 'bar';
    return {
      type, data: { labels, datasets },
      options: {
        responsive: true, maintainAspectRatio: false, animation: anim ? { duration: 350 } : false,
        indexAxis: kind === 'bar' ? 'y' : 'x',
        plugins: { title: { display: !!o.chart.title, text: o.chart.title, font: { size: 16, weight: '400' }, color: '#595959' }, legend: { display: o.chart.legend !== false && (pie || datasets.length > 1), position: 'bottom', labels: { color: '#595959', boxWidth: 12 } } },
        scales: pie || type === 'radar' ? {} : { x: { stacked: kind === 'stacked', grid: { color: '#e6e6e6', display: kind === 'bar' }, ticks: { color: '#595959' } }, y: { stacked: kind === 'stacked', grid: { color: '#e6e6e6', display: kind !== 'bar' }, ticks: { color: '#595959' }, beginAtZero: true } },
      },
    };
  }
  function drawChart(o, cv) { if (charts.has(o.id)) charts.get(o.id).destroy(); charts.set(o.id, new Chart(cv, chartConfig(o))); }
  OB.refreshCharts = () => { for (const o of sh().objects) if (o.type === 'chart' && charts.has(o.id)) { const ch = charts.get(o.id); const { labels, datasets } = chartConfig(o).data; ch.data.labels = labels; datasets.forEach((d, i) => { if (ch.data.datasets[i]) Object.assign(ch.data.datasets[i], { data: d.data, label: d.label }); else ch.data.datasets.push(d); }); ch.data.datasets.length = datasets.length; ch.update('none'); } };
  OB.chartPng = (o) => { const cv = document.createElement('canvas'); cv.width = o.w * 2; cv.height = o.h * 2; cv.style.width = `${o.w}px`; cv.style.height = `${o.h}px`; const box = document.createElement('div'); box.style.cssText = `position:fixed;left:-9999px;top:0;width:${o.w}px;height:${o.h}px`; box.appendChild(cv); document.body.appendChild(box); const cfg = chartConfig(o, false); cfg.options.responsive = false; cfg.options.devicePixelRatio = 2; const ch = new Chart(cv, cfg); const url = ch.toBase64Image('image/png'); ch.destroy(); box.remove(); const out = document.createElement('canvas'); out.width = cv.width; out.height = cv.height; const g = out.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, out.width, out.height); const img = new Image(); img.src = url; return url; };

  // ------------------------------------------------------------------ interaction
  function bind(el, o) {
    el.addEventListener('mousedown', (e) => {
      if (e.button !== 0) { OB.select(o.id); return; }
      e.stopPropagation(); e.preventDefault(); GS.closePopups(); if (GS.grid.editing) GS.grid.commit();
      OB.select(o.id);
      const handle = e.target.dataset?.h; const start = { x: e.clientX, y: e.clientY, p: pos(o), w: o.w, h: o.h };
      const elNow = () => $(`#objLayer .sobj[data-id="${o.id}"]`);
      const moveFn = (ev) => {
        const dx = (ev.clientX - start.x) / z(), dy = (ev.clientY - start.y) / z(); const el2 = elNow(); if (!el2) return;
        if (!handle) { el2.style.left = `${start.p.x + dx * z()}px`; el2.style.top = `${start.p.y + dy * z()}px`; return; }
        let { w, h } = start; let x = start.p.x, y = start.p.y;
        if (handle.includes('e')) w = Math.max(20, start.w + dx); if (handle.includes('s')) h = Math.max(20, start.h + dy);
        if (handle.includes('w')) { w = Math.max(20, start.w - dx); x = start.p.x + (start.w - w) * z(); } if (handle.includes('n')) { h = Math.max(20, start.h - dy); y = start.p.y + (start.h - h) * z(); }
        if (e.shiftKey && o.type === 'image' && handle.length === 2) { const ratio = start.w / start.h; h = w / ratio; }
        Object.assign(el2.style, { left: `${x}px`, top: `${y}px`, width: `${w * z()}px`, height: `${h * z()}px` }); el2._size = { w, h, x, y };
      };
      const upFn = (ev) => {
        window.removeEventListener('mousemove', moveFn); window.removeEventListener('mouseup', upFn);
        const el2 = elNow(); if (!el2) return;
        const x = parseFloat(el2.style.left), y = parseFloat(el2.style.top); const moved = Math.abs(ev.clientX - start.x) + Math.abs(ev.clientY - start.y) > 2;
        if (!moved) return;
        const size = el2._size;
        GS.tx(handle ? 'Resize' : 'Move', () => GS.structural(sh(), () => { o.anchor = anchorAt(x, y); if (size) { o.w = Math.round(size.w); o.h = Math.round(size.h); } }, { t: 'objects' }), { force: !GS.readOnly });
        OB.render();
      };
      window.addEventListener('mousemove', moveFn); window.addEventListener('mouseup', upFn);
    });
    el.addEventListener('dblclick', (e) => { e.stopPropagation(); if (o.type === 'chart') OB.editChart(o); else if (o.type === 'textbox') OB.editText(o); });
    el.addEventListener('contextmenu', (e) => { e.preventDefault(); e.stopPropagation(); OB.select(o.id); OB.menu(o, e); });
  }
  function anchorAt(x, y) { // wrap px -> cell anchor with offset
    const h = GS.grid.hit(Math.max(x, 1), Math.max(y, 1)); const s = sh();
    let r = h.r ?? 0, c = h.c ?? 0; if (h.area !== 'cell') { r = s.rows.indexAt(0); c = s.cols.indexAt(0); }
    return { r, c, dx: Math.round((x - GS.grid.colX(c)) / z()), dy: Math.round((y - GS.grid.rowY(r)) / z()) };
  }
  OB.select = (id) => { if (OB.selected === id) return; OB.selected = id; OB.render(); GS.ribbon?.update(); };
  OB.deselect = () => { if (!OB.selected) return; OB.selected = null; OB.render(); GS.ribbon?.update(); };
  OB.current = () => sh().objects.find((x) => x.id === OB.selected) || null;
  OB.remove = (o = OB.current()) => { if (!o) return; GS.tx('Delete', () => GS.structural(sh(), () => { sh().objects = sh().objects.filter((x) => x !== o); }, { t: 'objects' })); OB.selected = null; OB.render(); GS.ribbon?.update(); };
  OB.order = (o, how) => { GS.tx('Arrange', () => GS.structural(sh(), () => { const list = sh().objects; const i = list.indexOf(o); list.splice(i, 1); if (how === 'front') list.push(o); else if (how === 'back') list.unshift(o); else if (how === 'forward') list.splice(Math.min(list.length, i + 1), 0, o); else list.splice(Math.max(0, i - 1), 0, o); }, { t: 'objects' })); OB.render(); };
  OB.menu = (o, e) => GS.menu(GS.at(e.clientX, e.clientY), [
    ...(o.type === 'chart' ? [{ label: 'Change Chart Type...', icon: 'bar_chart', run: () => OB.editChart(o) }, { label: 'Select Data...', icon: 'table_chart', run: () => OB.editChart(o) }, '-'] : []),
    ...(o.type === 'textbox' ? [{ label: 'Edit Text', icon: 'edit', run: () => OB.editText(o) }, '-'] : []),
    { label: 'Bring to Front', icon: 'flip_to_front', run: () => OB.order(o, 'front') }, { label: 'Send to Back', icon: 'flip_to_back', run: () => OB.order(o, 'back') }, '-',
    { label: 'Copy', icon: 'content_copy', run: () => { GS.clipObj = JSON.parse(JSON.stringify(o)); GS.toast('Copied'); } }, { label: 'Delete', icon: 'delete', run: () => OB.remove(o) },
  ]);
  const place = () => { const s = sh(); const r = s.sel.ar, c = s.sel.c2 + 1; return { r, c, dx: 8, dy: 4 }; };
  OB.add = (o) => { if (GS.source?.type === 'google' && !OB._warned) { OB._warned = true; GS.toast('Pictures, charts and text boxes are kept in geeSheets only. Google Sheets doesn\'t receive them yet.', 6000); } GS.tx('Insert', () => GS.structural(sh(), () => sh().objects.push(o), { t: 'objects' }), { force: !GS.readOnly }); OB.selected = o.id; OB.render(); GS.ribbon?.update(); };
  OB.insertImage = async () => {
    const files = await window.host?.pickImages?.(); if (!files?.length) return;
    for (const f of files) { const url = GS.bufToDataUrl(f.data, GS.MIME[f.ext] || 'image/png'); const img = await new Promise((res) => { const i = new Image(); i.onload = () => res(i); i.onerror = () => res(null); i.src = url; }); let w = img?.naturalWidth || 300, h = img?.naturalHeight || 200; const k = Math.min(1, 480 / w, 360 / h); OB.add({ id: GS.uid('img'), type: 'image', anchor: place(), w: Math.round(w * k), h: Math.round(h * k), src: url }); }
  };
  OB.insertChart = (kind = 'column') => {
    const s = sh(); let g = GS.norm(s.sel); if (g.r1 === g.r2 && g.c1 === g.c2) g = GS.ops.currentRegion();
    if (GS.isEmpty(GS.getCell(s, g.r1, g.c1)) && g.r1 === g.r2) { GS.toast('Select the data you want to chart first.'); return; }
    OB.add({ id: GS.uid('ch'), type: 'chart', anchor: { r: g.r1, c: g.c2 + 2, dx: 0, dy: 0 }, w: 480, h: 290, chart: { kind, range: GS.rangeAddr(g), sid: s.id, title: kind === 'pie' || kind === 'doughnut' ? GS.formatValue(GS.getCell(s, g.r1, g.c2)?.v) || 'Chart Title' : 'Chart Title' } });
  };
  OB.insertTextBox = () => OB.add({ id: GS.uid('tb'), type: 'textbox', anchor: place(), w: 200, h: 80, text: 'Text', style: { font: { size: 11 } } });
  OB.editText = async (o) => { const t = await GS.dialog('Edit Text', `<textarea id="tbT" rows="5" style="width:100%">${esc(o.text || '')}</textarea>`, [{ label: 'OK', primary: true, run: (sc) => sc.querySelector('#tbT').value }, { label: 'Cancel', value: null }]); if (t == null) return; GS.tx('Edit Text', () => GS.structural(sh(), () => { o.text = t; }, { t: 'objects' })); OB.render(); };
  OB.editChart = async (o) => {
    const kinds = [['column', 'bar_chart', 'Column'], ['stacked', 'stacked_bar_chart', 'Stacked Column'], ['bar', 'align_horizontal_left', 'Bar'], ['line', 'show_chart', 'Line'], ['area', 'area_chart', 'Area'], ['pie', 'pie_chart', 'Pie'], ['doughnut', 'donut_large', 'Doughnut'], ['scatter', 'scatter_plot', 'Scatter'], ['radar', 'radar', 'Radar']];
    const r = await GS.dialog('Chart', `<div class="fl">Chart type<div class="bd-presets" style="flex-wrap:wrap">${kinds.map(([k, i, l]) => `<button data-k="${k}" class="${o.chart.kind === k ? 'on' : ''}" style="${o.chart.kind === k ? 'border-color:var(--brand);background:var(--sel)' : ''}">${ic(i)}<span>${l}</span></button>`).join('')}</div></div><label class="fl">Chart title<input id="chT" value="${esc(o.chart.title || '')}"></label><label class="fl">Data range<input id="chR" value="${esc(o.chart.range)}"></label><label class="chk"><input type="checkbox" id="chRow" ${o.chart.byRow ? 'checked' : ''}> Series in rows</label><label class="chk"><input type="checkbox" id="chL" ${o.chart.legend !== false ? 'checked' : ''}> Show legend</label>`, [{ label: 'OK', primary: true, run: (sc) => ({ kind: sc.querySelector('.bd-presets button.on')?.dataset.k || o.chart.kind, title: sc.querySelector('#chT').value, range: sc.querySelector('#chR').value.trim(), byRow: sc.querySelector('#chRow').checked, legend: sc.querySelector('#chL').checked }) }, { label: 'Cancel', value: null }], { width: 520, onOpen: (sc) => sc.querySelectorAll('.bd-presets button').forEach((b) => { b.onclick = () => { sc.querySelectorAll('.bd-presets button').forEach((x) => { x.classList.remove('on'); x.style.cssText = ''; }); b.classList.add('on'); b.style.cssText = 'border-color:var(--brand);background:var(--sel)'; }; }) });
    if (!r) return; if (!GS.parseRange(r.range)) { GS.toast('That data range isn\'t valid.'); return; }
    GS.tx('Edit Chart', () => GS.structural(sh(), () => { Object.assign(o.chart, r); }, { t: 'objects' })); OB.render();
  };
  OB.pasteObject = () => { if (!GS.clipObj) return false; const o = JSON.parse(JSON.stringify(GS.clipObj)); o.id = GS.uid('o'); o.anchor = place(); OB.add(o); return true; };

  OB.init = () => {
    GS.grid.scroller().addEventListener('mousedown', () => OB.deselect(), true);
    document.addEventListener('keydown', (e) => { if (!OB.selected || e.target.closest?.('input,textarea')) return; const o = OB.current(); if (!o) return; if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); e.stopPropagation(); OB.remove(o); } if (e.key === 'Escape') OB.deselect(); if (/^Arrow/.test(e.key)) { e.preventDefault(); e.stopPropagation(); const d = e.shiftKey ? 10 : 1; GS.tx('Move', () => GS.structural(sh(), () => { o.anchor.dx = (o.anchor.dx || 0) + (e.key === 'ArrowLeft' ? -d : e.key === 'ArrowRight' ? d : 0); o.anchor.dy = (o.anchor.dy || 0) + (e.key === 'ArrowUp' ? -d : e.key === 'ArrowDown' ? d : 0); }, { t: 'objects' })); OB.layout(); } }, true);
    GS.listeners.add((op) => { if (op.t === 'tx' || op.t === 'undo' || op.t === 'redo') { if (op.t !== 'tx') OB.render(); else requestAnimationFrame(OB.refreshCharts); } });
  };
})(window.GS);
