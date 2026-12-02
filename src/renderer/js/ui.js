'use strict';
/* geeSheets — UI kit: helpers, popups, menus, dialogs, color picker */
window.GS = window.GS || {};
(function (GS) {
  const $ = GS.$ = (s, r = document) => r.querySelector(s);
  const $$ = GS.$$ = (s, r = document) => [...r.querySelectorAll(s)];
  const esc = GS.esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  GS.ic = (n, c = '') => `<span class="ms ${c}">${n}</span>`;
  GS.clamp = (v, a, b) => Math.max(a, Math.min(b, v));
  let seq = 1; GS.uid = (p = 'o') => `${p}${Date.now().toString(36)}${(seq++).toString(36)}`;
  GS.PX_PER_CM = 96 / 2.54; GS.PX_PER_PT = 96 / 72;
  const ic = GS.ic;

  let toastT;
  GS.toast = (msg, ms = 3000) => {
    let t = $('#toast'); if (!t) { t = document.createElement('div'); t.id = 'toast'; document.body.appendChild(t); }
    t.textContent = msg; t.classList.add('on'); clearTimeout(toastT); toastT = setTimeout(() => t.classList.remove('on'), ms);
  };
  GS.busy = (msg) => {
    let b = $('#busy'); if (!msg) { b?.remove(); return; }
    if (!b) { b = document.createElement('div'); b.id = 'busy'; document.body.appendChild(b); }
    b.innerHTML = `<div class="bx"><div class="spin"></div><span>${esc(msg)}</span></div>`;
  };
  GS.dialog = (title, html, buttons = [{ label: 'OK', primary: true }], opts = {}) => new Promise((resolve) => {
    const sc = document.createElement('div'); sc.className = 'modal-scrim';
    sc.innerHTML = `<div class="modal" style="${opts.width ? `width:${opts.width}px` : ''}"><div class="mh"><span>${esc(title)}</span><button class="mx" title="Close">${ic('close')}</button></div><div class="mb">${html}</div><div class="mf">${buttons.map((b, i) => `<button class="btn ${b.primary ? 'primary' : ''}" data-i="${i}">${esc(b.label)}</button>`).join('')}</div></div>`;
    $('#popups').appendChild(sc);
    const close = (v) => { sc.classList.add('closing'); setTimeout(() => sc.remove(), 140); document.removeEventListener('keydown', key, true); resolve(v); };
    const key = (e) => { if (e.key === 'Escape') { e.stopPropagation(); close(null); } if (e.key === 'Enter' && !e.target.matches('textarea')) { const p = buttons.findIndex((b) => b.primary); if (p >= 0) { e.preventDefault(); e.stopPropagation(); sc.querySelector(`[data-i="${p}"]`).click(); } } };
    document.addEventListener('keydown', key, true);
    sc.querySelector('.mx').onclick = () => close(null);
    sc.querySelectorAll('.mf .btn').forEach((b) => b.onclick = () => { const bt = buttons[+b.dataset.i]; const r = bt.run ? bt.run(sc) : bt.value ?? bt.label; if (r !== false) close(r); });
    opts.onOpen?.(sc);
    setTimeout(() => sc.querySelector('input,select,textarea')?.focus(), 30);
  });
  GS.confirm = (title, text, ok = 'OK') => GS.dialog(title, `<p>${esc(text)}</p>`, [{ label: ok, primary: true, value: true }, { label: 'Cancel', value: false }]);
  GS.prompt = (title, label, value = '') => GS.dialog(title, `<label class="fl">${esc(label)}<input id="dlgIn" value="${esc(value)}"></label>`, [{ label: 'OK', primary: true, run: (sc) => sc.querySelector('#dlgIn').value }, { label: 'Cancel', value: null }]);

  // popups & menus
  GS.closePopups = () => { $$('.popup:not(.closing)').forEach((p) => { p.classList.add('closing'); p.style.pointerEvents = 'none'; setTimeout(() => p.remove(), 110); }); $$('.rb.open').forEach((b) => b.classList.remove('open')); };
  GS.at = (x, y) => ({ getBoundingClientRect: () => ({ left: x, right: x, top: y, bottom: y }), classList: { add() {}, remove() {} }, contains: () => false });
  GS.popup = (anchor, html, opts = {}) => {
    if (!opts.keep) GS.closePopups();
    const p = document.createElement('div'); p.className = `popup ${opts.cls || ''}`; p.innerHTML = html;
    document.body.appendChild(p);
    const r = anchor.getBoundingClientRect();
    let left = opts.alignRight ? r.right - p.offsetWidth : opts.side ? r.right + 2 : r.left;
    let top = opts.side ? r.top : opts.above ? r.top - p.offsetHeight - 6 : r.bottom + 2;
    left = Math.max(4, Math.min(left, innerWidth - p.offsetWidth - 4));
    if (top + p.offsetHeight > innerHeight - 4) top = Math.max(4, (opts.side ? r.bottom : r.top) - p.offsetHeight - 2);
    p.style.left = `${left}px`; p.style.top = `${top}px`;
    anchor.classList?.add('open');
    setTimeout(() => {
      const h = (e) => { if (!p.contains(e.target) && !anchor.contains?.(e.target) && !e.target.closest?.('.submenu')) { p.remove(); anchor.classList?.remove('open'); document.removeEventListener('mousedown', h, true); } };
      document.addEventListener('mousedown', h, true);
    }, 0);
    return p;
  };
  const itemHtml = (it, i, attr = 'i') => {
    if (it === '-') return '<div class="msep"></div>';
    if (it.header) return `<div class="mhd">${esc(it.header)}</div>`;
    const icon = it.icon ? (it.icon.startsWith('<') ? `<span class="mic">${it.icon}</span>` : ic(it.icon, it.iconCls || '')) : '<span class="mic"></span>';
    return `<div class="mi${it.disabled ? ' dis' : ''}${it.sub ? ' has-sub' : ''}" data-${attr}="${i}" ${it.style ? `style="${it.style}"` : ''}>${it.check != null ? `<span class="mck">${it.check ? ic('check') : ''}</span>` : ''}${icon}<span class="ml">${esc(it.label)}</span>${it.kbd ? `<span class="mk">${esc(it.kbd)}</span>` : ''}${it.sub ? ic('chevron_right', 'sub') : ''}</div>`;
  };
  GS.menu = (anchor, items, opts = {}) => {
    const p = GS.popup(anchor, `<div class="menu-list">${items.map((it, i) => itemHtml(it, i)).join('')}</div>`, opts);
    p.querySelectorAll('.mi[data-i]').forEach((m) => {
      const it = items[+m.dataset.i];
      m.onmousedown = (e) => e.preventDefault();
      if (it.sub) m.addEventListener('mouseenter', () => { $$('.submenu').forEach((s) => s.remove()); const sp = document.createElement('div'); sp.className = 'popup submenu'; sp.innerHTML = `<div class="menu-list">${it.sub.map((s, j) => itemHtml(s, j, 'j')).join('')}</div>`; document.body.appendChild(sp); const r = m.getBoundingClientRect(); sp.style.left = `${Math.min(r.right, innerWidth - sp.offsetWidth - 4)}px`; sp.style.top = `${Math.min(r.top, innerHeight - sp.offsetHeight - 4)}px`; sp.querySelectorAll('.mi[data-j]').forEach((x) => { x.onmousedown = (e) => e.preventDefault(); x.onclick = () => { GS.closePopups(); it.sub[+x.dataset.j].run?.(); }; }); });
      else m.addEventListener('mouseenter', () => $$('.submenu').forEach((s) => s.remove()));
      if (!it.sub && !it.disabled) m.onclick = () => { GS.closePopups(); it.run?.(); };
    });
    return p;
  };

  // color picker (Word palette)
  const THEME = [['#FFFFFF', '#F2F2F2', '#D9D9D9', '#BFBFBF', '#A6A6A6', '#7F7F7F'], ['#000000', '#7F7F7F', '#595959', '#404040', '#262626', '#0D0D0D'], ['#E8E8E8', '#D1D1D1', '#AEAEAE', '#747474', '#3A3A3A', '#171717'], ['#0E2841', '#C0D7EF', '#83AFDF', '#4580C5', '#091B2C', '#050E16'],
    ['#156082', '#C1E4F5', '#83CAEB', '#45B0E1', '#104862', '#0A3041'], ['#E97132', '#FBE2D5', '#F7C7AC', '#F2AA84', '#C04F15', '#80350E'], ['#196B24', '#C0F0C8', '#83E28E', '#47D459', '#124F1A', '#0C3511'], ['#0F9ED5', '#CAEEFB', '#95DCF7', '#61CBF3', '#0B76A0', '#074F6A'],
    ['#A02B93', '#F2CEEF', '#E59EDD', '#D86DCB', '#77206D', '#501549'], ['#4EA72E', '#D9F2D0', '#B4E5A2', '#8ED973', '#3A7C22', '#275317']];
  const STD = ['#C00000', '#FF0000', '#FFC000', '#FFFF00', '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0'];
  GS.recentColors = [];
  GS.colorPicker = (anchor, onPick, opts = {}) => {
    const sw = (c) => `<button class="sw" data-c="${c}" title="${c}" style="background:${c}"></button>`;
    let rows = '';
    for (let r = 0; r < 6; r++) rows += `<div class="swr">${THEME.map((col) => sw(col[r])).join('')}</div>`;
    const html = `<div class="cp">${opts.auto ? `<div class="mi" data-x="auto">${ic('format_color_reset')}<span class="ml">${esc(opts.auto)}</span></div><div class="msep"></div>` : ''}<div class="cph">Theme Colors</div>${rows}<div class="cph">Standard Colors</div><div class="swr">${STD.map(sw).join('')}</div>
      ${GS.recentColors.length ? `<div class="cph">Recent Colors</div><div class="swr">${GS.recentColors.map(sw).join('')}</div>` : ''}<div class="msep"></div>
      ${opts.none ? `<div class="mi" data-x="none">${ic('block')}<span class="ml">${esc(opts.none)}</span></div>` : ''}<div class="mi" data-x="more">${ic('palette')}<span class="ml">More Colors...</span></div></div>`;
    const p = GS.popup(anchor, html, { keep: opts.keep });
    p.onmousedown = (e) => { if (!e.target.closest('input')) e.preventDefault(); };
    p.querySelectorAll('.sw').forEach((b) => b.onclick = () => { GS.closePopups(); onPick(b.dataset.c); });
    p.querySelector('[data-x="auto"]')?.addEventListener('click', () => { GS.closePopups(); onPick('auto'); });
    p.querySelector('[data-x="none"]')?.addEventListener('click', () => { GS.closePopups(); onPick(null); });
    p.querySelector('[data-x="more"]').onclick = () => {
      GS.closePopups(); const saved = null;
      const i = document.createElement('input'); i.type = 'color'; i.style.cssText = 'position:fixed;left:-100px'; document.body.appendChild(i);
      i.onchange = () => { const c = i.value.toUpperCase(); GS.recentColors = [c, ...GS.recentColors.filter((x) => x !== c)].slice(0, 10); onPick(c); i.remove(); };
      i.click();
    };
    return p;
  };
  GS.readAsDataUrl = (file) => new Promise((r) => { const fr = new FileReader(); fr.onload = () => r(fr.result); fr.readAsDataURL(file); });
  GS.bufToDataUrl = (buf, mime) => { const b = new Uint8Array(buf); let s = ''; for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000)); return `data:${mime};base64,${btoa(s)}`; };
  GS.dataUrlToBytes = (u) => { const bin = atob(u.split(',')[1] || ''); const o = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) o[i] = bin.charCodeAt(i); return o; };
  GS.MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp', emf: 'image/x-emf', wmf: 'image/x-wmf', tif: 'image/tiff', tiff: 'image/tiff' };
})(window.GS);
