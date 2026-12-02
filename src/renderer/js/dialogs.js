'use strict';
/* geeSheets — dialogs, formula autocomplete and tooltips */
(function (GS) {
  const { $, $$, esc, ic } = GS;
  const D = GS.dialogs = {};
  const sh = () => GS.sheet();
  const sel = () => GS.norm(sh().sel);
  const cellAt = () => GS.getCell(sh(), sh().sel.ar, sh().sel.ac);

  // ------------------------------------------------------------------ function catalogue (for Insert Function + autocomplete)
  const F = (cat, args, desc) => ({ cat, args, desc });
  GS.FN = {
    SUM: F('Math & Trig', 'number1, [number2], ...', 'Adds all the numbers in a range of cells.'), AVERAGE: F('Statistical', 'number1, [number2], ...', 'Returns the average (arithmetic mean) of its arguments.'), COUNT: F('Statistical', 'value1, [value2], ...', 'Counts the number of cells in a range that contain numbers.'), COUNTA: F('Statistical', 'value1, [value2], ...', 'Counts the number of cells in a range that are not empty.'),
    MAX: F('Statistical', 'number1, [number2], ...', 'Returns the largest value in a set of values.'), MIN: F('Statistical', 'number1, [number2], ...', 'Returns the smallest number in a set of values.'), IF: F('Logical', 'logical_test, [value_if_true], [value_if_false]', 'Checks whether a condition is met, and returns one value if TRUE, and another value if FALSE.'),
    IFS: F('Logical', 'logical_test1, value_if_true1, ...', 'Checks whether one or more conditions are met and returns a value corresponding to the first TRUE condition.'), IFERROR: F('Logical', 'value, value_if_error', 'Returns value_if_error if expression is an error and the value of the expression itself otherwise.'), AND: F('Logical', 'logical1, [logical2], ...', 'Checks whether all arguments are TRUE.'), OR: F('Logical', 'logical1, [logical2], ...', 'Checks whether any of the arguments are TRUE.'), NOT: F('Logical', 'logical', 'Changes FALSE to TRUE, or TRUE to FALSE.'),
    SUMIF: F('Math & Trig', 'range, criteria, [sum_range]', 'Adds the cells specified by a given condition or criteria.'), SUMIFS: F('Math & Trig', 'sum_range, criteria_range1, criteria1, ...', 'Adds the cells specified by a given set of conditions or criteria.'), COUNTIF: F('Statistical', 'range, criteria', 'Counts the number of cells within a range that meet the given condition.'), COUNTIFS: F('Statistical', 'criteria_range1, criteria1, ...', 'Counts the number of cells specified by a given set of conditions or criteria.'), AVERAGEIF: F('Statistical', 'range, criteria, [average_range]', 'Finds average for the cells specified by a given condition.'),
    VLOOKUP: F('Lookup & Reference', 'lookup_value, table_array, col_index_num, [range_lookup]', 'Looks for a value in the leftmost column of a table, and then returns a value in the same row from a column you specify.'), HLOOKUP: F('Lookup & Reference', 'lookup_value, table_array, row_index_num, [range_lookup]', 'Looks for a value in the top row of a table and returns the value in the same column from a row you specify.'), XLOOKUP: F('Lookup & Reference', 'lookup_value, lookup_array, return_array, [if_not_found]', 'Searches a range for a match and returns the corresponding item from a second range.'), INDEX: F('Lookup & Reference', 'array, row_num, [column_num]', 'Returns a value or reference of the cell at the intersection of a particular row and column.'), MATCH: F('Lookup & Reference', 'lookup_value, lookup_array, [match_type]', 'Returns the relative position of an item in an array that matches a specified value.'),
    ROUND: F('Math & Trig', 'number, num_digits', 'Rounds a number to a specified number of digits.'), ROUNDUP: F('Math & Trig', 'number, num_digits', 'Rounds a number up, away from zero.'), ROUNDDOWN: F('Math & Trig', 'number, num_digits', 'Rounds a number down, toward zero.'), ABS: F('Math & Trig', 'number', 'Returns the absolute value of a number.'), MOD: F('Math & Trig', 'number, divisor', 'Returns the remainder after a number is divided by a divisor.'), POWER: F('Math & Trig', 'number, power', 'Returns the result of a number raised to a power.'), SQRT: F('Math & Trig', 'number', 'Returns the square root of a number.'), INT: F('Math & Trig', 'number', 'Rounds a number down to the nearest integer.'), RAND: F('Math & Trig', '', 'Returns a random number greater than or equal to 0 and less than 1.'), RANDBETWEEN: F('Math & Trig', 'bottom, top', 'Returns a random number between the numbers you specify.'), PRODUCT: F('Math & Trig', 'number1, [number2], ...', 'Multiplies all the numbers given as arguments.'), SUMPRODUCT: F('Math & Trig', 'array1, [array2], ...', 'Returns the sum of the products of corresponding ranges or arrays.'),
    TODAY: F('Date & Time', '', 'Returns the current date formatted as a date.'), NOW: F('Date & Time', '', 'Returns the current date and time formatted as a date and time.'), DATE: F('Date & Time', 'year, month, day', 'Returns the number that represents the date.'), YEAR: F('Date & Time', 'serial_number', 'Returns the year of a date.'), MONTH: F('Date & Time', 'serial_number', 'Returns the month, a number from 1 (January) to 12 (December).'), DAY: F('Date & Time', 'serial_number', 'Returns the day of the month, a number from 1 to 31.'), WEEKDAY: F('Date & Time', 'serial_number, [return_type]', 'Returns a number from 1 to 7 identifying the day of the week of a date.'), DATEDIF: F('Date & Time', 'start_date, end_date, unit', 'Calculates the number of days, months, or years between two dates.'), EDATE: F('Date & Time', 'start_date, months', 'Returns the serial number of the date that is the indicated number of months before or after the start date.'), EOMONTH: F('Date & Time', 'start_date, months', 'Returns the serial number of the last day of the month before or after a specified number of months.'), NETWORKDAYS: F('Date & Time', 'start_date, end_date, [holidays]', 'Returns the number of whole workdays between two dates.'), DAYS: F('Date & Time', 'end_date, start_date', 'Returns the number of days between the two dates.'),
    CONCAT: F('Text', 'text1, [text2], ...', 'Concatenates a list or range of text strings.'), CONCATENATE: F('Text', 'text1, [text2], ...', 'Joins several text strings into one text string.'), TEXTJOIN: F('Text', 'delimiter, ignore_empty, text1, ...', 'Concatenates a list of text strings using a delimiter.'), LEFT: F('Text', 'text, [num_chars]', 'Returns the specified number of characters from the start of a text string.'), RIGHT: F('Text', 'text, [num_chars]', 'Returns the specified number of characters from the end of a text string.'), MID: F('Text', 'text, start_num, num_chars', 'Returns the characters from the middle of a text string.'), LEN: F('Text', 'text', 'Returns the number of characters in a text string.'), TRIM: F('Text', 'text', 'Removes all spaces from a text string except for single spaces between words.'), UPPER: F('Text', 'text', 'Converts a text string to all uppercase letters.'), LOWER: F('Text', 'text', 'Converts all letters in a text string to lowercase.'), PROPER: F('Text', 'text', 'Converts a text string to proper case.'), TEXT: F('Text', 'value, format_text', 'Converts a value to text in a specific number format.'), SUBSTITUTE: F('Text', 'text, old_text, new_text, [instance_num]', 'Replaces existing text with new text in a text string.'), FIND: F('Text', 'find_text, within_text, [start_num]', 'Returns the starting position of one text string within another (case-sensitive).'), SEARCH: F('Text', 'find_text, within_text, [start_num]', 'Returns the number of the character at which a specific character or text string is first found.'), VALUE: F('Text', 'text', 'Converts a text string that represents a number to a number.'),
    PMT: F('Financial', 'rate, nper, pv, [fv], [type]', 'Calculates the payment for a loan based on constant payments and a constant interest rate.'), FV: F('Financial', 'rate, nper, pmt, [pv], [type]', 'Returns the future value of an investment.'), PV: F('Financial', 'rate, nper, pmt, [fv], [type]', 'Returns the present value of an investment.'), NPV: F('Financial', 'rate, value1, [value2], ...', 'Returns the net present value of an investment.'), IPMT: F('Financial', 'rate, per, nper, pv, [fv], [type]', 'Returns the interest payment for a given period.'), PPMT: F('Financial', 'rate, per, nper, pv, [fv], [type]', 'Returns the payment on the principal for a given period.'), RATE: F('Financial', 'nper, pmt, pv, [fv], [type], [guess]', 'Returns the interest rate per period of a loan or an annuity.'),
    MEDIAN: F('Statistical', 'number1, [number2], ...', 'Returns the median, or the number in the middle of the set of given numbers.'), MODE: F('Statistical', 'number1, [number2], ...', 'Returns the most frequently occurring value.'), STDEV: F('Statistical', 'number1, [number2], ...', 'Estimates standard deviation based on a sample.'), LARGE: F('Statistical', 'array, k', 'Returns the k-th largest value in a data set.'), SMALL: F('Statistical', 'array, k', 'Returns the k-th smallest value in a data set.'), RANK: F('Statistical', 'number, ref, [order]', 'Returns the rank of a number in a list of numbers.'), MAXIFS: F('Statistical', 'max_range, criteria_range1, criteria1, ...', 'Returns the maximum value among cells specified by a given set of conditions.'), MINIFS: F('Statistical', 'min_range, criteria_range1, criteria1, ...', 'Returns the minimum value among cells specified by a given set of conditions.'),
    ISBLANK: F('Information', 'value', 'Checks whether a reference is to an empty cell.'), ISNUMBER: F('Information', 'value', 'Checks whether a value is a number.'), ISTEXT: F('Information', 'value', 'Checks whether a value is text.'), ISERROR: F('Information', 'value', 'Checks whether a value is an error.'), NA: F('Information', '', 'Returns the error value #N/A.'), ROW: F('Lookup & Reference', '[reference]', 'Returns the row number of a reference.'), COLUMN: F('Lookup & Reference', '[reference]', 'Returns the column number of a reference.'), ROWS: F('Lookup & Reference', 'array', 'Returns the number of rows in a reference or array.'), COLUMNS: F('Lookup & Reference', 'array', 'Returns the number of columns in an array or reference.'), CHOOSE: F('Lookup & Reference', 'index_num, value1, [value2], ...', 'Chooses a value from a list of values, based on an index number.'), SWITCH: F('Logical', 'expression, value1, result1, ...', 'Evaluates an expression against a list of values and returns the result corresponding to the first matching value.'), HYPERLINK: F('Lookup & Reference', 'link_location, [friendly_name]', 'Creates a shortcut or jump that opens a document or web page.'),
  };
  const fnInfo = (n) => GS.FN[n] || { cat: 'Other', args: '...', desc: '' };

  // ------------------------------------------------------------------ autocomplete while typing a formula
  let ac = null;
  GS.closeAutocomplete = () => { ac?.el.remove(); ac = null; $('.fn-tip')?.remove(); };
  GS.autocomplete = (input) => {
    const v = input.value; const pos = input.selectionStart;
    if (!v.startsWith('=')) { GS.closeAutocomplete(); return; }
    const before = v.slice(0, pos); const m = /([A-Za-z][A-Za-z0-9.]*)$/.exec(before);
    $('.fn-tip')?.remove();
    // argument tip for the function the caret is inside
    let depth = 0; let fnName = null;
    for (let i = before.length - 1; i >= 0; i--) { const ch = before[i]; if (ch === ')') depth++; else if (ch === '(') { if (depth === 0) { const mm = /([A-Za-z][A-Za-z0-9.]*)$/.exec(before.slice(0, i)); fnName = mm?.[1]?.toUpperCase(); break; } depth--; } }
    if (fnName) { const info = fnInfo(fnName); const r = input.getBoundingClientRect(); const tip = document.createElement('div'); tip.className = 'fn-tip'; tip.innerHTML = `<b>${esc(fnName)}</b>(${esc(info.args)})`; document.body.appendChild(tip); tip.style.left = `${r.left}px`; tip.style.top = `${r.bottom + 2}px`; }
    if (!m || /[A-Z]{1,3}\d+$/i.test(m[1]) && !GS.calc.functionNames().some((n) => n.startsWith(m[1].toUpperCase()) && n !== m[1].toUpperCase())) { ac?.el.remove(); ac = null; return; }
    const q = m[1].toUpperCase();
    const names = [...new Set([...Object.keys(GS.wb.names), ...GS.calc.functionNames()])].filter((n) => n.toUpperCase().startsWith(q)).slice(0, 12);
    if (!names.length) { ac?.el.remove(); ac = null; return; }
    ac?.el.remove();
    const r = input.getBoundingClientRect(); const el = document.createElement('div'); el.className = 'popup ac'; el.style.left = `${r.left}px`; el.style.top = `${r.bottom + (fnName ? 22 : 2)}px`;
    el.innerHTML = `<div class="ac-list">${names.map((n, i) => `<div class="ac-item${i === 0 ? ' on' : ''}" data-n="${esc(n)}">${ic(GS.wb.names[n] ? 'label' : 'function')}<span>${esc(n)}</span></div>`).join('')}</div><div class="ac-tip">${esc(fnInfo(names[0]).desc)}</div>`;
    document.body.appendChild(el);
    ac = { el, names, idx: 0, input, q };
    el.querySelectorAll('.ac-item').forEach((it, i) => { it.onmousedown = (e) => { e.preventDefault(); ac.idx = i; accept(); }; });
  };
  function accept() {
    if (!ac) return; const n = ac.names[ac.idx]; const inp = ac.input; const pos = inp.selectionStart; const before = inp.value.slice(0, pos).replace(/([A-Za-z][A-Za-z0-9.]*)$/, ''); const isFn = !GS.wb.names[n];
    const ins = isFn ? `${n}(` : n; inp.value = before + ins + inp.value.slice(pos); const p = (before + ins).length; inp.setSelectionRange(p, p);
    GS.closeAutocomplete(); inp.dispatchEvent(new Event('input'));
  }
  GS.autocompleteKey = (e) => {
    if (!ac) return false;
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); ac.idx = (ac.idx + (e.key === 'ArrowDown' ? 1 : -1) + ac.names.length) % ac.names.length; ac.el.querySelectorAll('.ac-item').forEach((x, i) => x.classList.toggle('on', i === ac.idx)); ac.el.querySelector('.ac-tip').textContent = fnInfo(ac.names[ac.idx]).desc; return true; }
    if (e.key === 'Tab') { e.preventDefault(); accept(); return true; }
    if (e.key === 'Escape') { e.preventDefault(); GS.closeAutocomplete(); return true; }
    return false;
  };

  // ------------------------------------------------------------------ hover tips
  let noteT = null;
  GS.showNoteTip = (h, e) => {
    clearTimeout(noteT); const old = $('#noteTip');
    const cell = h.area === 'cell' ? GS.getCell(sh(), h.r, h.c) : null;
    if (!cell?.note && !cell?.dv?.prompt) { old?.remove(); return; }
    if (old && old.dataset.k === `${h.r}:${h.c}`) return;
    noteT = setTimeout(() => { $('#noteTip')?.remove(); const t = document.createElement('div'); t.id = 'noteTip'; t.dataset.k = `${h.r}:${h.c}`; t.textContent = cell.note || cell.dv.prompt; document.body.appendChild(t); t.style.left = `${e.clientX + 14}px`; t.style.top = `${e.clientY + 10}px`; }, 350);
  };
  GS.hideNoteTip = () => { clearTimeout(noteT); $('#noteTip')?.remove(); };
  GS.showSizeTip = (e, text) => { let t = $('#sizeTip'); if (!t) { t = document.createElement('div'); t.id = 'sizeTip'; document.body.appendChild(t); } t.textContent = text; t.style.left = `${e.clientX + 12}px`; t.style.top = `${e.clientY - 28}px`; };
  GS.hideSizeTip = () => $('#sizeTip')?.remove();

  // ------------------------------------------------------------------ Format Cells (Ctrl+1)
  D.formatCells = async (tab = 'number') => {
    const st = GS.ops.activeStyle(); const cell = cellAt(); const v = typeof cell?.v === 'number' ? cell.v : 1234.5678;
    const cats = [['General', 'General'], ['Number', '0.00'], ['Currency', '"₺"#,##0.00'], ['Accounting', '_-"₺"* #,##0.00_-;-"₺"* #,##0.00_-;_-"₺"* "-"??_-;_-@_-'], ['Date', GS.locale.dateFmt], ['Time', 'h:mm:ss'], ['Percentage', '0.00%'], ['Fraction', '# ?/?'], ['Scientific', '0.00E+00'], ['Text', '@'], ['Custom', st.numFmt || 'General']];
    const curCat = (() => { const f = st.numFmt || 'General'; if (f === 'General') return 'General'; if (f === '@') return 'Text'; if (/%/.test(f)) return 'Percentage'; if (/E\+/i.test(f)) return 'Scientific'; if (/\?\/\?/.test(f)) return 'Fraction'; if (GS.isDateFmt(f)) return /[dy]/i.test(f.replace(/"[^"]*"/g, '')) ? 'Date' : 'Time'; if (/\*/.test(f)) return 'Accounting'; if (/[$€£₺¥]/.test(f)) return 'Currency'; if (/^[#0,.]+$/.test(f)) return 'Number'; return 'Custom'; })();
    const B = st.border || {}; const sides = { t: !!B.t, b: !!B.b, l: !!B.l, r: !!B.r };
    const html = `<div class="fc-tabs">${['number|Number', 'align|Alignment', 'font|Font', 'border|Border', 'fill|Fill', 'protect|Protection'].map((x) => { const [k, l] = x.split('|'); return `<button data-t="${k}" class="${k === tab ? 'on' : ''}">${l}</button>`; }).join('')}</div>
      <div class="fc-pane ${tab === 'number' ? 'on' : ''}" data-p="number"><div class="fc-row"><div><div class="muted">Category:</div><div class="fc-cats">${cats.map(([c]) => `<div data-c="${c}" class="${c === curCat ? 'on' : ''}">${c}</div>`).join('')}</div></div><div><div class="muted">Sample</div><div class="fc-sample" id="fcSample"></div><label class="fl">Type / format code<input id="fcFmt" value="${esc(st.numFmt || 'General')}"></label><div class="muted" id="fcHint">General format cells have no specific number format.</div></div></div></div>
      <div class="fc-pane ${tab === 'align' ? 'on' : ''}" data-p="align"><div class="grid2"><label class="fl">Horizontal<select id="fcH">${['general|General', 'left|Left (Indent)', 'center|Center', 'right|Right (Indent)'].map((x) => { const [k, l] = x.split('|'); return `<option value="${k}" ${(st.align?.h || 'general') === k ? 'selected' : ''}>${l}</option>`; }).join('')}</select></label><label class="fl">Vertical<select id="fcV">${['top|Top', 'center|Center', 'bottom|Bottom'].map((x) => { const [k, l] = x.split('|'); return `<option value="${k}" ${(st.align?.v || 'bottom') === k ? 'selected' : ''}>${l}</option>`; }).join('')}</select></label><label class="fl">Indent<input type="number" id="fcI" min="0" max="15" value="${st.align?.indent || 0}"></label><div></div></div><label class="chk"><input type="checkbox" id="fcW" ${st.align?.wrap ? 'checked' : ''}> Wrap text</label><label class="chk"><input type="checkbox" id="fcM"> Merge cells</label></div>
      <div class="fc-pane ${tab === 'font' ? 'on' : ''}" data-p="font"><div class="grid2"><label class="fl">Font<select id="fcF">${GS.FONT_LIST.map((f) => `<option ${(st.font?.name || GS.DEFAULT_FONT.name) === f ? 'selected' : ''}>${f}</option>`).join('')}</select></label><label class="fl">Size<input type="number" id="fcS" min="1" max="409" value="${st.font?.size || 11}"></label><label class="fl">Color<input type="color" id="fcC" value="${st.font?.color || '#000000'}"></label><div></div></div><label class="chk"><input type="checkbox" id="fcB" ${st.font?.bold ? 'checked' : ''}> Bold</label><label class="chk"><input type="checkbox" id="fcIt" ${st.font?.italic ? 'checked' : ''}> Italic</label><label class="chk"><input type="checkbox" id="fcU" ${st.font?.underline ? 'checked' : ''}> Underline</label><label class="chk"><input type="checkbox" id="fcSt" ${st.font?.strike ? 'checked' : ''}> Strikethrough</label></div>
      <div class="fc-pane ${tab === 'border' ? 'on' : ''}" data-p="border"><div class="bd-presets"><button data-b="none">${ic('border_clear')}None</button><button data-b="outside">${ic('border_outer')}Outline</button><button data-b="inside">${ic('border_inner')}Inside</button><button data-b="all">${ic('border_all')}All</button></div><div class="grid2"><label class="fl">Style<select id="fcBs">${['thin|Thin', 'medium|Medium', 'thick|Thick', 'dashed|Dashed', 'dotted|Dotted', 'double|Double'].map((x) => { const [k, l] = x.split('|'); return `<option value="${k}">${l}</option>`; }).join('')}</select></label><label class="fl">Color<input type="color" id="fcBc" value="#000000"></label></div><p class="muted">Edges: ${['t|Top', 'b|Bottom', 'l|Left', 'r|Right'].map((x) => { const [k, l] = x.split('|'); return `<label class="chk" style="display:inline-flex;margin-right:10px"><input type="checkbox" data-side="${k}" ${sides[k] ? 'checked' : ''}> ${l}</label>`; }).join('')}</p></div>
      <div class="fc-pane ${tab === 'fill' ? 'on' : ''}" data-p="fill"><label class="chk"><input type="checkbox" id="fcNoFill" ${st.fill ? '' : 'checked'}> No Color</label><label class="fl">Background color<input type="color" id="fcBg" value="${st.fill || '#ffffff'}"></label></div>
      <div class="fc-pane ${tab === 'protect' ? 'on' : ''}" data-p="protect"><p class="muted">Locking cells or hiding formulas has no effect until you protect the worksheet (Review tab, Protect Sheet).</p></div>`;
    let border = null;
    const res = await GS.dialog('Format Cells', html, [{ label: 'OK', primary: true, run: (sc) => sc }, { label: 'Cancel', value: null }], { width: 560, onOpen: (sc) => {
      sc.querySelectorAll('.fc-tabs button').forEach((b) => { b.onclick = () => { sc.querySelectorAll('.fc-tabs button').forEach((x) => x.classList.toggle('on', x === b)); sc.querySelectorAll('.fc-pane').forEach((p) => p.classList.toggle('on', p.dataset.p === b.dataset.t)); }; });
      const fmt = sc.querySelector('#fcFmt'); const sample = sc.querySelector('#fcSample');
      const upd = () => { sample.textContent = GS.formatValue(typeof cell?.v === 'string' && fmt.value !== '@' ? cell.v : v, fmt.value) || ' '; };
      fmt.oninput = upd; upd();
      sc.querySelectorAll('.fc-cats div').forEach((d) => { d.onclick = () => { sc.querySelectorAll('.fc-cats div').forEach((x) => x.classList.toggle('on', x === d)); const c = cats.find((x) => x[0] === d.dataset.c); if (d.dataset.c !== 'Custom') fmt.value = c[1]; sc.querySelector('#fcHint').textContent = { General: 'General format cells have no specific number format.', Number: 'Number is used for general display of numbers.', Currency: 'Currency formats are used for general monetary values.', Accounting: 'Accounting formats line up the currency symbols and decimal points in a column.', Date: 'Date formats display date and time serial numbers as date values.', Time: 'Time formats display date and time serial numbers as time values.', Percentage: 'Percentage formats multiply the cell value by 100 and display the result with a percent symbol.', Fraction: 'Fraction formats display numbers as fractions.', Scientific: 'Scientific formats display numbers in exponential notation.', Text: 'Text format cells are treated as text even when a number is in the cell.', Custom: 'Type the number format code, using one of the existing codes as a starting point.' }[d.dataset.c]; upd(); }; });
      sc.querySelectorAll('.bd-presets button').forEach((b) => { b.onclick = () => { border = b.dataset.b; sc.querySelectorAll('[data-side]').forEach((x) => { x.checked = border === 'all' || border === 'outside'; }); }; });
    } });
    if (!res) return;
    const q = (id) => res.querySelector(id);
    const patch = { numFmt: q('#fcFmt').value === 'General' ? null : q('#fcFmt').value, align: { h: q('#fcH').value === 'general' ? null : q('#fcH').value, v: q('#fcV').value === 'bottom' ? null : q('#fcV').value, indent: +q('#fcI').value || null, wrap: q('#fcW').checked || null }, font: { name: q('#fcF').value === GS.DEFAULT_FONT.name ? null : q('#fcF').value, size: +q('#fcS').value === 11 ? null : +q('#fcS').value, color: q('#fcC').value.toUpperCase() === '#000000' ? null : q('#fcC').value.toUpperCase(), bold: q('#fcB').checked || null, italic: q('#fcIt').checked || null, underline: q('#fcU').checked || null, strike: q('#fcSt').checked || null }, fill: q('#fcNoFill').checked ? null : q('#fcBg').value.toUpperCase() };
    GS.ops.style(patch, 'Format Cells');
    const bs = q('#fcBs').value, bc = q('#fcBc').value;
    if (border) GS.ops.borders(border, bs, bc);
    else { const want = {}; res.querySelectorAll('[data-side]').forEach((x) => { want[x.dataset.side] = x.checked; }); if (Object.entries(want).some(([k, on]) => on !== sides[k])) GS.ops.style((s0) => { const b = { ...(s0.border || {}) }; for (const [k, on] of Object.entries(want)) { if (on && !b[k]) b[k] = { style: bs, color: bc }; if (!on) delete b[k]; } return { border: Object.keys(b).length ? b : null }; }, 'Borders'); }
    if (q('#fcM').checked) GS.ops.merge('center');
  };

  // ------------------------------------------------------------------ Find & Replace, Go To
  D.find = async (replace = false) => {
    let last = null;
    await GS.dialog('Find and Replace', `<div class="fc-tabs"><button data-t="find" class="${replace ? '' : 'on'}">Find</button><button data-t="replace" class="${replace ? 'on' : ''}">Replace</button></div><label class="fl">Find what:<input id="frF" value="${esc(GS.formatValue(cellAt()?.v) || '')}"></label><label class="fl" id="frRw" style="${replace ? '' : 'display:none'}">Replace with:<input id="frR"></label><div class="grid2"><label class="chk"><input type="checkbox" id="frCase"> Match case</label><label class="chk"><input type="checkbox" id="frWhole"> Match entire cell contents</label><label class="fl">Within<select id="frIn"><option value="sheet">Sheet</option><option value="book">Workbook</option></select></label><label class="fl">Look in<select id="frLook"><option value="v">Values</option><option value="f">Formulas</option></select></label></div><p class="muted" id="frMsg"></p>`,
      [{ label: 'Find Next', run: (sc) => { last = findNext(sc, last); return false; } }, { label: 'Replace', run: (sc) => { replaceOne(sc); last = findNext(sc, last); return false; } }, { label: 'Replace All', run: (sc) => { replaceAll(sc); return false; } }, { label: 'Close', primary: true, value: null }],
      { width: 480, onOpen: (sc) => { sc.querySelectorAll('.fc-tabs button').forEach((b) => { b.onclick = () => { sc.querySelectorAll('.fc-tabs button').forEach((x) => x.classList.toggle('on', x === b)); sc.querySelector('#frRw').style.display = b.dataset.t === 'replace' ? '' : 'none'; }; }); } });
  };
  function matches(sc, cell) {
    const q = sc.querySelector('#frF').value; if (!q) return false; const mc = sc.querySelector('#frCase').checked; const whole = sc.querySelector('#frWhole').checked;
    const text = sc.querySelector('#frLook').value === 'f' && cell.f != null ? `=${cell.f}` : GS.formatValue(cell.v, cell.s?.numFmt);
    const a = mc ? text : text.toLowerCase(), b = mc ? q : q.toLowerCase();
    return whole ? a === b : a.includes(b);
  }
  function findNext(sc, last) {
    const sheets = sc.querySelector('#frIn').value === 'book' ? GS.wb.sheets : [sh()]; const all = [];
    for (const s of sheets) { const keys = [...s.cells.keys()].map((k) => k.split(':').map(Number)).sort((a, b) => a[0] - b[0] || a[1] - b[1]); for (const [r, c] of keys) { const cell = s.cells.get(GS.key(r, c)); if (matches(sc, cell)) all.push({ s, r, c }); } }
    const msg = sc.querySelector('#frMsg');
    if (!all.length) { msg.textContent = "geeSheets couldn't find what you were looking for."; return null; }
    let i = last ? all.findIndex((x) => x.s === last.s && x.r === last.r && x.c === last.c) + 1 : 0; if (i >= all.length || i < 0) i = 0;
    const hit = all[i]; if (hit.s !== sh()) GS.ops.switchSheet(GS.wb.sheets.indexOf(hit.s)); GS.grid.select(hit.r, hit.c); msg.textContent = `${i + 1} of ${all.length} cell(s) found.`;
    return hit;
  }
  function replaceIn(sc, s, r, c) {
    const cell = GS.getCell(s, r, c); const q = sc.querySelector('#frF').value; const rep = sc.querySelector('#frR').value; const mc = sc.querySelector('#frCase').checked;
    const re = new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), mc ? 'g' : 'gi');
    const src = cell.f != null ? `=${cell.f}` : GS.grid.rawText(cell); const out = sc.querySelector('#frWhole').checked ? rep : src.replace(re, rep);
    GS.ops.enterValue(s, r, c, out);
  }
  function replaceOne(sc) { const c = cellAt(); if (c && matches(sc, c)) replaceIn(sc, sh(), sh().sel.ar, sh().sel.ac); }
  function replaceAll(sc) { const sheets = sc.querySelector('#frIn').value === 'book' ? GS.wb.sheets : [sh()]; let n = 0; for (const s of sheets) for (const [k, cell] of [...s.cells]) if (matches(sc, cell)) { const [r, c] = k.split(':').map(Number); replaceIn(sc, s, r, c); n++; } sc.querySelector('#frMsg').textContent = `All done. geeSheets made ${n} replacement${n === 1 ? '' : 's'}.`; }
  D.goTo = async () => {
    const names = Object.keys(GS.wb.names);
    const ref = await GS.dialog('Go To', `${names.length ? `<div class="cs-list">${names.map((n) => `<div class="mi" data-n="${esc(n)}">${ic('label')}<span class="ml">${esc(n)}</span></div>`).join('')}</div>` : ''}<label class="fl">Reference:<input id="goR" placeholder="e.g. B12 or Sheet2!A1:C5"></label>`, [{ label: 'OK', primary: true, run: (sc) => sc.querySelector('#goR').value }, { label: 'Special...', value: '__special' }, { label: 'Cancel', value: null }], { width: 360, onOpen: (sc) => sc.querySelectorAll('[data-n]').forEach((m) => { m.onclick = () => { sc.querySelector('#goR').value = m.dataset.n; }; }) });
    if (ref === '__special') return D.goToSpecial();
    if (ref) GS.jumpTo(ref);
  };
  D.goToSpecial = async () => {
    const kind = await GS.dialog('Go To Special', ['notes|Notes', 'constants|Constants', 'formulas|Formulas', 'blanks|Blanks', 'errors|Formula errors', 'validation|Data validation'].map((x, i) => { const [k, l] = x.split('|'); return `<label class="rad"><input type="radio" name="gs" value="${k}" ${i === 1 ? 'checked' : ''}> ${l}</label>`; }).join(''), [{ label: 'OK', primary: true, run: (sc) => sc.querySelector('input[name=gs]:checked').value }, { label: 'Cancel', value: null }], { width: 300 });
    if (!kind) return; const s = sh(); const u = GS.used(s); const hits = [];
    for (let r = 0; r <= u.r2; r++) for (let c = 0; c <= u.c2; c++) { const cell = GS.getCell(s, r, c); const ok = { notes: !!cell?.note, constants: cell && cell.f == null && cell.v != null, formulas: cell?.f != null, blanks: GS.isEmpty(cell), errors: GS.isErr(cell?.v), validation: !!cell?.dv }[kind]; if (ok) hits.push({ r, c }); }
    if (!hits.length) { GS.toast('No cells were found.'); return; }
    GS.grid.extra = hits.slice(1, 2000).map(({ r, c }) => ({ r1: r, c1: c, r2: r, c2: c, ar: r, ac: c })); s.sel = { r1: hits[0].r, c1: hits[0].c, r2: hits[0].r, c2: hits[0].c, ar: hits[0].r, ac: hits[0].c }; GS.grid.render(); GS.onSelection?.();
  };

  // ------------------------------------------------------------------ links, notes
  D.link = async () => {
    const s = sh(); const cell = cellAt(); const text = GS.formatValue(cell?.v);
    const r = await GS.dialog('Insert Hyperlink', `<label class="fl">Text to display<input id="lkT" value="${esc(text)}"></label><label class="fl">Address<input id="lkU" placeholder="https://… or Sheet2!A1" value="${esc(cell?.link || '')}"></label>`, [{ label: 'OK', primary: true, run: (sc) => ({ t: sc.querySelector('#lkT').value, u: sc.querySelector('#lkU').value.trim() }) }, { label: 'Remove Link', value: { remove: true } }, { label: 'Cancel', value: null }]);
    if (!r) return; const rr = s.sel.ar, cc = s.sel.ac;
    if (r.remove) { GS.ops.clear('links'); return; }
    if (!r.u) return; const url = /^(https?:|mailto:|#)/.test(r.u) || /!/.test(r.u) ? r.u : `https://${r.u}`;
    GS.tx('Hyperlink', () => GS.setCell(s, rr, cc, { link: url, ...(r.t !== text || cell?.v == null ? { v: r.t || url } : {}) })); GS.calc.changed([{ sh: s, r: rr, c: cc }]); GS.grid.render();
  };
  D.note = async () => {
    const s = sh(); const cell = cellAt(); const r = s.sel.ar, c = s.sel.ac;
    const t = await GS.dialog(cell?.note ? 'Edit Note' : 'New Note', `<textarea id="ntT" rows="5" style="width:100%" placeholder="${esc(GS.wb.props.author || localStorage.getItem('gs-author') || '')}:">${esc(cell?.note || '')}</textarea>`, [{ label: 'OK', primary: true, run: (sc) => sc.querySelector('#ntT').value }, { label: 'Cancel', value: null }]);
    if (t == null) return; GS.tx('Note', () => GS.setCell(s, r, c, { note: t.trim() ? t : null })); GS.grid.render();
  };
  D.pickFromList = () => {
    const s = sh(); const c = s.sel.ac; const vals = new Set(); for (let r = s.sel.ar - 1; r >= 0 && !GS.isEmpty(GS.getCell(s, r, c)); r--) vals.add(GS.formatValue(GS.getCell(s, r, c).v)); for (let r = s.sel.ar + 1; !GS.isEmpty(GS.getCell(s, r, c)); r++) vals.add(GS.formatValue(GS.getCell(s, r, c).v));
    if (!vals.size) { GS.toast('There are no values above or below this cell to pick from.'); return; }
    const rc = GS.grid.cellRect(s.sel.ar, c); const wr = GS.grid.wrapRect();
    GS.menu(GS.at(wr.left + rc.x, wr.top + rc.y + rc.h), [...vals].sort().map((v) => ({ label: v, run: () => GS.ops.enterValue(s, s.sel.ar, c, v) })));
  };

  // ------------------------------------------------------------------ data validation
  D.dataValidation = async () => {
    const s = sh(); const cur = cellAt()?.dv || {};
    const r = await GS.dialog('Data Validation', `<label class="fl">Allow<select id="dvT">${['any|Any value', 'list|List', 'checkbox|Checkbox', 'whole|Whole number', 'decimal|Decimal', 'textLength|Text length'].map((x) => { const [k, l] = x.split('|'); return `<option value="${k}" ${(cur.type || 'any') === k ? 'selected' : ''}>${l}</option>`; }).join('')}</select></label>
      <div id="dvList"><label class="fl">Source (comma-separated items, or a range like =$A$1:$A$9)<input id="dvSrc" value="${esc(cur.range ? `=${cur.range}` : (cur.values || []).join(','))}"></label><label class="chk"><input type="checkbox" id="dvChips" ${cur.chips !== false ? 'checked' : ''}> Show items as coloured chips</label><label class="chk"><input type="checkbox" id="dvArrow" ${cur.showArrow !== false ? 'checked' : ''}> In-cell dropdown</label></div>
      <div id="dvNum"><div class="grid2"><label class="fl">Data<select id="dvOp">${['between|between', 'notBetween|not between', 'eq|equal to', 'ne|not equal to', 'gt|greater than', 'lt|less than', 'ge|greater than or equal to', 'le|less than or equal to'].map((x) => { const [k, l] = x.split('|'); return `<option value="${k}" ${(cur.op || 'between') === k ? 'selected' : ''}>${l}</option>`; }).join('')}</select></label><div></div><label class="fl">Minimum / value<input id="dvA" value="${esc(cur.values?.[0] ?? '')}"></label><label class="fl">Maximum<input id="dvB" value="${esc(cur.values?.[1] ?? '')}"></label></div></div>
      <label class="chk"><input type="checkbox" id="dvStrict" ${cur.strict !== false ? 'checked' : ''}> Reject invalid data (show an error)</label><label class="fl">Input message (shown when hovering)<input id="dvP" value="${esc(cur.prompt || '')}"></label>`,
      [{ label: 'OK', primary: true, run: (sc) => sc }, { label: 'Clear All', value: 'clear' }, { label: 'Cancel', value: null }], { width: 480, onOpen: (sc) => { const t = sc.querySelector('#dvT'); const sync = () => { sc.querySelector('#dvList').style.display = t.value === 'list' ? '' : 'none'; sc.querySelector('#dvNum').style.display = ['whole', 'decimal', 'textLength'].includes(t.value) ? '' : 'none'; }; t.onchange = sync; sync(); } });
    if (!r) return; const g = sel(); const cells = [];
    let dv = null;
    if (r !== 'clear') {
      const q = (id) => r.querySelector(id); const type = q('#dvT').value;
      if (type === 'list') { const src = q('#dvSrc').value.trim(); dv = src.startsWith('=') ? { type: 'list', range: src.slice(1) } : { type: 'list', values: src.split(/[,;]/).map((x) => x.trim()).filter(Boolean) }; dv.chips = q('#dvChips').checked; dv.showArrow = q('#dvArrow').checked; }
      else if (type === 'checkbox') dv = { type: 'checkbox' };
      else if (type !== 'any') dv = { type, op: q('#dvOp').value, values: [q('#dvA').value, q('#dvB').value].filter((x) => x !== '') };
      if (dv) { dv.strict = q('#dvStrict').checked; if (q('#dvP').value) dv.prompt = q('#dvP').value; }
    }
    GS.tx('Data Validation', () => { for (let rr = g.r1; rr <= Math.min(g.r2, g.r1 + 20000); rr++) for (let cc = g.c1; cc <= Math.min(g.c2, g.c1 + 200); cc++) { GS.setCell(s, rr, cc, { dv: dv ? JSON.parse(JSON.stringify(dv)) : null, ...(dv?.type === 'checkbox' && GS.getCell(s, rr, cc)?.v == null ? { v: false } : {}) }); cells.push({ sh: s, r: rr, c: cc }); } });
    GS.calc.changed(cells); GS.grid.render();
  };

  // ------------------------------------------------------------------ sort
  D.sort = async () => {
    const s = sh(); let g = sel(); if (g.r1 === g.r2 && g.c1 === g.c2) g = GS.ops.currentRegion(); const header = GS.ops.detectHeader(s, g);
    const colLabel = (c, hdr) => (hdr ? GS.formatValue(GS.getCell(s, g.r1, c)?.v) || `Column ${GS.colName(c)}` : `Column ${GS.colName(c)}`);
    const opts = (hdr, cur) => [...Array(g.c2 - g.c1 + 1).keys()].map((i) => `<option value="${g.c1 + i}" ${g.c1 + i === cur ? 'selected' : ''}>${esc(colLabel(g.c1 + i, hdr))}</option>`).join('');
    const row = (i, c, desc, hdr) => `<div class="sort-row" data-i="${i}"><span>${i ? 'Then by' : 'Sort by'}</span><select class="sc">${opts(hdr, c)}</select><select class="so"><option value="asc">A to Z / Smallest to Largest</option><option value="desc" ${desc ? 'selected' : ''}>Z to A / Largest to Smallest</option></select><button class="ibtn rm" title="Delete Level">${ic('close')}</button></div>`;
    const res = await GS.dialog('Sort', `<p class="muted">Sorting ${GS.rangeAddr(g)}</p><label class="chk"><input type="checkbox" id="srH" ${header ? 'checked' : ''}> My data has headers</label><div id="srRows">${row(0, s.sel.ac, false, header)}</div><button class="btn sm" id="srAdd">${ic('add')} Add Level</button>`, [{ label: 'OK', primary: true, run: (sc) => ({ header: sc.querySelector('#srH').checked, keys: [...sc.querySelectorAll('.sort-row')].map((x) => ({ c: +x.querySelector('.sc').value, desc: x.querySelector('.so').value === 'desc' })) }) }, { label: 'Cancel', value: null }], { width: 560, onOpen: (sc) => { const wire = () => sc.querySelectorAll('.rm').forEach((b) => { b.onclick = () => { if (sc.querySelectorAll('.sort-row').length > 1) b.closest('.sort-row').remove(); }; }); wire(); sc.querySelector('#srAdd').onclick = () => { sc.querySelector('#srRows').insertAdjacentHTML('beforeend', row(sc.querySelectorAll('.sort-row').length, g.c1, false, sc.querySelector('#srH').checked)); wire(); }; } });
    if (res) GS.ops.sortRange(g, res.keys, res.header);
  };

  // ------------------------------------------------------------------ conditional formatting
  const PRESETS = { red: { fill: '#FFC7CE', font: { color: '#9C0006' } }, yellow: { fill: '#FFEB9C', font: { color: '#9C5700' } }, green: { fill: '#C6EFCE', font: { color: '#006100' } }, redText: { font: { color: '#9C0006' } }, redFill: { fill: '#FFC7CE' }, bold: { font: { bold: true } } };
  const presetSelect = `<label class="fl">with<select id="cfStyle"><option value="red">Light Red Fill with Dark Red Text</option><option value="yellow">Yellow Fill with Dark Yellow Text</option><option value="green">Green Fill with Dark Green Text</option><option value="redFill">Light Red Fill</option><option value="redText">Red Text</option><option value="bold">Bold</option></select></label>`;
  const addRule = (rule) => { const s = sh(); GS.tx('Conditional Formatting', () => GS.structural(s, () => s.cf.unshift(rule), { t: 'cf' })); GS.grid.render(); };
  D.cfRule = async (type, op) => {
    const g = sel(); const ranges = [g]; const labels = { gt: 'Greater Than', lt: 'Less Than', between: 'Between', eq: 'Equal To', contains: 'Text that Contains', top10: 'Top 10 Items', bottom10: 'Bottom 10 Items', aboveAverage: 'Above Average', belowAverage: 'Below Average', duplicates: 'Duplicate Values', formula: 'New Formatting Rule' };
    const key = type === 'cellIs' ? op : type === 'text' ? 'contains' : type;
    const body = type === 'cellIs' ? `<p>Format cells that are ${labels[op].toUpperCase()}:</p><input id="cfA" style="width:100%" placeholder="value">${op === 'between' ? '<p>and</p><input id="cfB" style="width:100%">' : ''}`
      : type === 'text' ? '<p>Format cells that contain the text:</p><input id="cfA" style="width:100%">'
        : type === 'top10' || type === 'bottom10' ? `<p>Format cells that rank in the ${type === 'top10' ? 'TOP' : 'BOTTOM'}:</p><input id="cfA" type="number" value="10" min="1" style="width:80px"> items <label class="chk"><input type="checkbox" id="cfPct"> %</label>`
          : type === 'formula' ? '<p>Format values where this formula is true (relative to the top-left cell):</p><input id="cfA" style="width:100%" placeholder="=$B2>100">' : '<p>Format cells that match this rule.</p>';
    const r = await GS.dialog(labels[key] || 'Conditional Formatting', `${body}${presetSelect}`, [{ label: 'OK', primary: true, run: (sc) => ({ a: sc.querySelector('#cfA')?.value, b: sc.querySelector('#cfB')?.value, pct: sc.querySelector('#cfPct')?.checked, style: PRESETS[sc.querySelector('#cfStyle').value] }) }, { label: 'Cancel', value: null }], { width: 420 });
    if (!r) return;
    if (type === 'cellIs') addRule({ ranges, type: 'cellIs', op, values: [r.a, r.b].filter((x) => x !== undefined), style: r.style });
    else if (type === 'text') addRule({ ranges, type: 'text', op: 'contains', values: [r.a], style: r.style });
    else if (type === 'top10' || type === 'bottom10') addRule({ ranges, type: 'top10', rank: +r.a || 10, percent: r.pct, bottom: type === 'bottom10', style: r.style });
    else if (type === 'aboveAverage' || type === 'belowAverage') addRule({ ranges, type: 'aboveAverage', below: type === 'belowAverage', style: r.style });
    else if (type === 'duplicates') addRule({ ranges, type: 'duplicates', style: r.style });
    else if (type === 'formula') addRule({ ranges, type: 'formula', values: [String(r.a).replace(/^=/, '')], style: r.style });
  };
  D.cfScale = (colors) => addRule({ ranges: [sel()], type: 'colorScale', colors });
  D.cfBar = (color) => addRule({ ranges: [sel()], type: 'dataBar', colors: [color] });
  D.cfClear = (scope) => { const s = sh(); const g = sel(); GS.tx('Clear Rules', () => GS.structural(s, () => { s.cf = scope === 'sheet' ? [] : s.cf.filter((rule) => !rule.ranges.some((x) => x.r1 <= g.r2 && x.r2 >= g.r1 && x.c1 <= g.c2 && x.c2 >= g.c1)); }, { t: 'cf' })); GS.grid.render(); };
  D.cfManage = async () => {
    const s = sh(); const desc = (R) => ({ cellIs: `Cell value ${R.op} ${R.values.join(' and ')}`, text: `Text contains "${R.values[0]}"`, formula: `Formula: =${R.values[0]}`, top10: `${R.bottom ? 'Bottom' : 'Top'} ${R.rank}${R.percent ? '%' : ''}`, aboveAverage: R.below ? 'Below average' : 'Above average', duplicates: R.unique ? 'Unique values' : 'Duplicate values', colorScale: 'Color scale', dataBar: 'Data bar', blank: 'Blanks', notBlank: 'No blanks', unsupported: 'Rule from Google Sheets (kept as is)' }[R.type] || R.type);
    const list = () => s.cf.map((R, i) => `<div class="cf-rule" data-i="${i}"><span class="cf-preview" style="background:${R.style?.fill || (R.colors ? `linear-gradient(90deg,${R.colors.join(',')})` : '#fff')};color:${R.style?.font?.color || '#000'}"></span><span style="flex:1">${esc(desc(R))}</span><span class="muted">${R.ranges.map(GS.rangeAddr).join(', ')}</span><button class="ibtn" data-del="${i}" title="Delete Rule">${ic('delete')}</button></div>`).join('') || '<p class="muted">There are no conditional formatting rules on this sheet.</p>';
    await GS.dialog('Conditional Formatting Rules Manager', `<div id="cfList">${list()}</div>`, [{ label: 'Close', primary: true }], { width: 560, onOpen: (sc) => { const wire = () => sc.querySelectorAll('[data-del]').forEach((b) => { b.onclick = () => { const i = +b.dataset.del; GS.tx('Delete Rule', () => GS.structural(s, () => s.cf.splice(i, 1), { t: 'cf' })); sc.querySelector('#cfList').innerHTML = list(); wire(); GS.grid.render(); }; }); wire(); } });
  };

  // ------------------------------------------------------------------ insert function
  D.insertFunction = async (cat) => {
    const all = GS.calc.functionNames(); const cats = ['Most Recently Used', 'All', ...new Set(Object.values(GS.FN).map((x) => x.cat))];
    let pick = null;
    const recent = JSON.parse(localStorage.getItem('gs-fnrecent') || '["SUM","AVERAGE","IF","COUNT","MAX","VLOOKUP"]');
    const listFor = (c, q = '') => (c === 'Most Recently Used' ? recent : c === 'All' ? all : Object.keys(GS.FN).filter((n) => GS.FN[n].cat === c)).filter((n) => !q || n.includes(q.toUpperCase()) || fnInfo(n).desc.toLowerCase().includes(q.toLowerCase()));
    const r = await GS.dialog('Insert Function', `<label class="fl">Search for a function:<input id="ifQ" placeholder="Type a brief description of what you want to do"></label><label class="fl">Or select a category:<select id="ifC">${cats.map((c) => `<option ${c === (cat || 'Most Recently Used') ? 'selected' : ''}>${c}</option>`).join('')}</select></label><div class="muted">Select a function:</div><div class="fn-list" id="ifL"></div><div class="fn-desc" id="ifD"></div>`, [{ label: 'OK', primary: true, run: () => pick || false }, { label: 'Cancel', value: null }], { width: 480, onOpen: (sc) => {
      const L = sc.querySelector('#ifL'); const draw = () => { const items = listFor(sc.querySelector('#ifC').value, sc.querySelector('#ifQ').value); L.innerHTML = items.map((n, i) => `<div data-n="${n}" class="${i === 0 ? 'on' : ''}">${n}</div>`).join(''); pick = items[0] || null; show(); L.querySelectorAll('div').forEach((d) => { d.onclick = () => { L.querySelectorAll('div').forEach((x) => x.classList.toggle('on', x === d)); pick = d.dataset.n; show(); }; d.ondblclick = () => { pick = d.dataset.n; sc.querySelector('.btn.primary').click(); }; }); };
      const show = () => { const i = fnInfo(pick); sc.querySelector('#ifD').innerHTML = pick ? `<b>${esc(pick)}(${esc(i.args)})</b><br>${esc(i.desc || 'No description available.')}` : ''; };
      sc.querySelector('#ifC').onchange = draw; sc.querySelector('#ifQ').oninput = () => { sc.querySelector('#ifC').value = 'All'; draw(); }; draw();
    } });
    if (!r) return;
    localStorage.setItem('gs-fnrecent', JSON.stringify([r, ...recent.filter((x) => x !== r)].slice(0, 10)));
    if (GS.grid.editing && GS.grid.isFormulaEditing()) { const v = GS.grid.editorValue(); GS.grid.setEditorValue(`${v}${r}(`); return; }
    GS.grid.startEdit(`=${r}(`);
  };

  // ------------------------------------------------------------------ names
  D.defineName = async () => {
    const g = sel(); const r = await GS.dialog('New Name', `<label class="fl">Name:<input id="dnN" value="${esc(String(GS.formatValue(cellAt()?.v) || '').replace(/[^\w.]/g, '_').replace(/^(\d)/, '_$1').slice(0, 40))}"></label><label class="fl">Refers to:<input id="dnR" value="=${esc(GS.quoteSheet(sh().name))}!${esc(GS.rangeAddr(g).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2'))}"></label>`, [{ label: 'OK', primary: true, run: (sc) => ({ n: sc.querySelector('#dnN').value.trim(), r: sc.querySelector('#dnR').value.trim().replace(/^=/, '') }) }, { label: 'Cancel', value: null }]);
    if (!r || !r.n) return; if (!/^[A-Za-z_\\][\w.]*$/.test(r.n) || GS.parseAddr(r.n)) { GS.toast('The name that you entered is not valid.'); return; }
    GS.wb.names[r.n] = r.r; GS.setDirty(true); GS.calc.recalcAll(); GS.grid.render(); GS.toast(`Defined name "${r.n}"`);
  };
  D.nameManager = async () => {
    const list = () => Object.entries(GS.wb.names).map(([n, d]) => `<div class="cf-rule">${ic('label')}<b style="flex:1">${esc(n)}</b><span class="muted">=${esc(d)}</span><button class="ibtn" data-del="${esc(n)}">${ic('delete')}</button></div>`).join('') || '<p class="muted">No names defined yet. Use Define Name to add one.</p>';
    await GS.dialog('Name Manager', `<div id="nmL">${list()}</div>`, [{ label: 'New...', run: () => { setTimeout(D.defineName, 50); return true; } }, { label: 'Close', primary: true }], { width: 520, onOpen: (sc) => { const wire = () => sc.querySelectorAll('[data-del]').forEach((b) => { b.onclick = () => { delete GS.wb.names[b.dataset.del]; GS.setDirty(true); sc.querySelector('#nmL').innerHTML = list(); wire(); }; }); wire(); } });
  };
  D.createFromSelection = () => {
    const s = sh(); const g = sel(); let n = 0;
    for (let c = g.c1; c <= g.c2; c++) { const label = GS.formatValue(GS.getCell(s, g.r1, c)?.v); if (!label || g.r2 <= g.r1) continue; const name = label.replace(/[^\w.]/g, '_').replace(/^(\d)/, '_$1'); GS.wb.names[name] = `${GS.quoteSheet(s.name)}!$${GS.colName(c)}$${g.r1 + 2}:$${GS.colName(c)}$${g.r2 + 1}`; n++; }
    GS.setDirty(true); GS.toast(n ? `Created ${n} name${n > 1 ? 's' : ''} from the top row.` : 'Select a range with labels in the top row first.');
  };

  // ------------------------------------------------------------------ workbook statistics
  D.stats = () => {
    const s = sh(); const u = GS.used(s); let cells = 0, formulas = 0; for (const s2 of GS.wb.sheets) for (const [, c] of s2.cells) { if (c.v != null || c.f != null) cells++; if (c.f != null) formulas++; }
    GS.dialog('Workbook Statistics', `<table class="keys"><tr><td><b>Current sheet</b></td><td></td></tr><tr><td>End of sheet</td><td>${u.r2 >= 0 ? GS.addr(u.r2, u.c2) : 'A1'}</td></tr><tr><td>Cells with data</td><td>${[...s.cells.values()].filter((c) => c.v != null || c.f != null).length}</td></tr><tr><td>Notes</td><td>${[...s.cells.values()].filter((c) => c.note).length}</td></tr><tr><td><b>Workbook</b></td><td></td></tr><tr><td>Sheets</td><td>${GS.wb.sheets.length}</td></tr><tr><td>Cells with data</td><td>${cells}</td></tr><tr><td>Formulas</td><td>${formulas}</td></tr><tr><td>Charts & pictures</td><td>${GS.wb.sheets.reduce((a, x) => a + x.objects.length, 0)}</td></tr></table>`);
  };
})(window.GS);
