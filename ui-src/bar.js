// The toolbar of the Slides screen. It makes no changes itself: each button calls a handler with what the person asked for.
export const FONTS = ['Arial', 'Calibri', 'Cambria', 'Comic Sans MS', 'Courier New', 'Garamond', 'Georgia', 'Impact', 'Lato', 'Open Sans', 'Palatino Linotype', 'Roboto', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana'];
export const SIZES = [8, 10, 12, 14, 16, 18, 20, 24, 28, 32, 36, 44, 54, 72, 96];
export const COLORS = [
  ['#000000', '#434343', '#666666', '#999999', '#b7b7b7', '#cccccc', '#d9d9d9', '#efefef', '#f3f3f3', '#ffffff'],
  ['#980000', '#ff0000', '#ff9900', '#ffff00', '#00ff00', '#00ffff', '#4a86e8', '#0000ff', '#9900ff', '#ff00ff'],
  ['#e6b8af', '#f4cccc', '#fce5cd', '#fff2cc', '#d9ead3', '#d0e0e3', '#c9daf8', '#cfe2f3', '#d9d2e9', '#ead1dc'],
  ['#cc4125', '#e06666', '#f6b26b', '#ffd966', '#93c47d', '#76a5af', '#6d9eeb', '#6fa8dc', '#8e7cc3', '#c27ba0'],
  ['#a61c00', '#cc0000', '#e69138', '#f1c232', '#6aa84f', '#45818e', '#3c78d8', '#3d85c6', '#674ea7', '#a64d79'],
  ['#5b0f00', '#660000', '#783f04', '#7f6000', '#274e13', '#0c343d', '#1c4587', '#073763', '#20124d', '#4c1130'],
];
export const stepSize = (cur, dir) => { const n = Number(cur) || 18; return dir > 0 ? SIZES.find((s) => s > n) ?? Math.min(400, n + 12) : [...SIZES].reverse().find((s) => s < n) ?? Math.max(1, n - 1); };
export const uniform = (values) => (values.length && values.every((v) => v === values[0]) ? values[0] : undefined);

const svg = (inner) => `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${inner}</svg>`;
const ICON = {
  left: svg('<path d="M4 6h16M4 10h10M4 14h16M4 18h10"/>'), center: svg('<path d="M4 6h16M7 10h10M4 14h16M7 18h10"/>'), right: svg('<path d="M4 6h16M10 10h10M4 14h16M10 18h10"/>'),
  bullets: svg('<path d="M9 6h11M9 12h11M9 18h11"/><circle cx="4.5" cy="6" r="1" fill="currentColor"/><circle cx="4.5" cy="12" r="1" fill="currentColor"/><circle cx="4.5" cy="18" r="1" fill="currentColor"/>'),
  numbers: svg('<path d="M10 6h10M10 12h10M10 18h10"/><text x="3" y="8" font-size="6" fill="currentColor" stroke="none">1</text><text x="3" y="14" font-size="6" fill="currentColor" stroke="none">2</text><text x="3" y="20" font-size="6" fill="currentColor" stroke="none">3</text>'),
  indent: svg('<path d="M4 6h16M11 10h9M11 14h9M4 18h16M4 9l3 3-3 3"/>'), outdent: svg('<path d="M4 6h16M11 10h9M11 14h9M4 18h16M7 9l-3 3 3 3"/>'),
  undo: svg('<path d="M9 14 4 9l5-5"/><path d="M4 9h10a6 6 0 0 1 0 12h-3"/>'), redo: svg('<path d="m15 14 5-5-5-5"/><path d="M20 9H10a6 6 0 0 0 0 12h3"/>'),
  table: svg('<rect x="4" y="5" width="16" height="14" rx="1"/><path d="M4 10h16M4 15h16M10 5v14M15 5v14"/>'), plus: svg('<path d="M12 5v14M5 12h14"/>'), minus: svg('<path d="M5 12h14"/>'), trash: svg('<path d="M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3"/>'),
  fill: svg('<path d="m19 11-8-8-8 8a4 4 0 0 0 0 5.6l2.4 2.4a4 4 0 0 0 5.6 0z"/><path d="M20 19a1.5 1.5 0 0 0 0 3 1.5 1.5 0 0 0 0-3z" fill="currentColor"/>'),
};
const SHAPES = [['rect', 'Rectangle'], ['roundRect', 'Rounded rectangle'], ['ellipse', 'Oval'], ['triangle', 'Triangle'], ['diamond', 'Diamond'], ['rightArrow', 'Arrow'], ['star5', 'Star'], ['line', 'Line']];

/** The bar as an element. h: { undo, redo, format(set), toggle(key), size(dir), para(set), list(type), indent(dir), fill(colour), line(colour), addText(), addShape(geom), addPicture(), newSlide(layoutIndex), duplicate(), deleteSlide(), deleteShape() }. */
export function buildBar(h, layouts = () => []) {
  const bar = document.createElement('div'); bar.className = 'fbar'; bar.setAttribute('role', 'toolbar'); bar.setAttribute('aria-label', 'Formatting');
  const btn = (key, label, html, on) => { const b = document.createElement('button'); b.type = 'button'; b.className = 'tb'; b.dataset.key = key; b.dataset.testid = `slides-${key}`; b.title = label; b.setAttribute('aria-label', label); b.innerHTML = html; b.onmousedown = (e) => e.preventDefault(); b.onclick = on; return b; };
  const sep = () => { const s = document.createElement('span'); s.className = 'sep'; return s; };
  const tableState = { cell: false };
  let pop = null; const close = () => { pop?.remove(); pop = null; };
  const open = (anchor, build) => { close(); pop = document.createElement('div'); pop.className = 'pop'; build(pop); document.body.append(pop); const r = anchor.getBoundingClientRect(); pop.style.left = `${Math.max(4, Math.min(r.left, innerWidth - pop.offsetWidth - 4))}px`; pop.style.top = `${r.bottom + 4}px`; pop.onmousedown = (e) => { if (!/^(INPUT|SELECT|TEXTAREA)$/.test(e.target.tagName)) e.preventDefault(); }; };
  document.addEventListener('mousedown', (e) => { if (pop && !pop.contains(e.target) && !e.target.closest?.('.fbar')) close(); }, true); document.addEventListener('keydown', (e) => { if (e.key === 'Escape') close(); });
  const item = (t, f) => { const b = document.createElement('button'); b.type = 'button'; b.className = 'wide'; b.textContent = t; b.onclick = () => { close(); f(); }; return b; };

  const ff = document.createElement('select'); ff.className = 'sel font'; ff.dataset.key = 'ff'; ff.dataset.testid = 'slides-font'; ff.title = 'Font'; ff.setAttribute('aria-label', 'Font'); ff.append(new Option('Font', '')); for (const f of FONTS) ff.append(new Option(f, f));
  ff.onchange = () => { if (ff.value) h.format({ ff: ff.value }); };
  const sz = document.createElement('input'); sz.className = 'size'; sz.dataset.key = 'sz'; sz.dataset.testid = 'slides-size'; sz.title = 'Font size (points)'; sz.setAttribute('aria-label', 'Font size (points)'); sz.type = 'text'; sz.inputMode = 'decimal'; sz.size = 3; sz.autocomplete = 'off';
  const setSize = () => { const n = Number(sz.value.replace(',', '.')); if (Number.isFinite(n) && n >= 1 && n <= 400) h.format({ sz: n }); else sz.value = ''; }; sz.onchange = setSize; sz.onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); setSize(); } };
  const colour = (key, label, glyph, apply) => { const b = btn(key, label, `${glyph}<i class="swatch"></i>`, () => open(b, (p) => {
    for (const row of COLORS) { const r = document.createElement('div'); r.className = 'row'; for (const c of row) { const s = document.createElement('button'); s.type = 'button'; s.className = 'cell'; s.title = c; s.style.background = c; s.onclick = () => { close(); apply(c); }; r.append(s); } p.append(r); }
    if (key !== 'c') { const none = document.createElement('button'); none.type = 'button'; none.className = 'wide'; none.textContent = 'None'; none.onclick = () => { close(); apply('none'); }; p.append(none); }
    const custom = document.createElement('label'); custom.className = 'custom'; custom.append('Custom '); const pick = document.createElement('input'); pick.type = 'color'; pick.onchange = () => { close(); apply(pick.value); }; custom.append(pick); p.append(custom);
  })); return b; };
  const insert = btn('insert', 'Insert', `${ICON.plus}<span>Insert</span>`, () => open(insert, (p) => {
    p.append(item('Text box', () => h.addText()), item('Picture…', () => h.addPicture()));
    const cap = document.createElement('div'); cap.className = 'cap'; cap.textContent = 'Shapes'; p.append(cap); for (const [g, t] of SHAPES) p.append(item(t, () => h.addShape(g)));
  })); insert.classList.add('text');
  const slide = btn('slide', 'Slide', `${ICON.plus}<span>Slide</span>`, () => open(slide, (p) => {
    const cap = document.createElement('div'); cap.className = 'cap'; cap.textContent = 'New slide'; p.append(cap);
    layouts().forEach((l, i) => p.append(item(l, () => h.newSlide(i + 1))));
    p.append(item('Duplicate slide', () => h.duplicate()), item('Delete slide', () => h.deleteSlide()));
  })); slide.classList.add('text');
  const table = btn('table', 'Table: rows and columns', `${ICON.table}<span>Table</span>`, () => open(table, (p) => {
    p.append(item('Add row above', () => h.table('rowAbove')), item('Add row below', () => h.table('rowBelow')), item('Add column left', () => h.table('colLeft')), item('Add column right', () => h.table('colRight')), item('Delete this row', () => h.table('delRow')), item('Delete this column', () => h.table('delCol')));
    if (!tableState.cell) for (const b of p.querySelectorAll('button')) if (/Delete|above|left/.test(b.textContent)) { b.disabled = true; b.style.opacity = '.4'; }
  })); table.classList.add('text');
  const align = (al) => btn(`al-${al}`, `Align ${al}`, ICON[al], () => h.para({ al }));
  bar.append(
    btn('undo', 'Undo (Ctrl+Z)', ICON.undo, () => h.undo()), btn('redo', 'Redo (Ctrl+Y)', ICON.redo, () => h.redo()), sep(), slide, insert, sep(),
    ff, btn('size-', 'Smaller', ICON.minus, () => h.size(-1)), sz, btn('size+', 'Bigger', ICON.plus, () => h.size(1)), sep(),
    btn('b', 'Bold (Ctrl+B)', '<b>B</b>', () => h.toggle('b')), btn('i', 'Italic (Ctrl+I)', '<i>I</i>', () => h.toggle('i')), btn('u', 'Underline (Ctrl+U)', '<u>U</u>', () => h.toggle('u')), colour('c', 'Text colour', '<span class="glyph">A</span>', (c) => h.format({ c })), sep(),
    align('left'), align('center'), align('right'), btn('bullets', 'Bulleted list', ICON.bullets, () => h.list('bullet')), btn('numbers', 'Numbered list', ICON.numbers, () => h.list('number')), btn('outdent', 'Decrease level', ICON.outdent, () => h.indent(-1)), btn('indent', 'Increase level', ICON.indent, () => h.indent(1)), sep(),
    colour('fill', 'Fill colour', ICON.fill, (c) => h.fill(c)), table, colour('line', 'Outline colour', '<span class="glyph box">&#9633;</span>', (c) => h.line(c)), btn('del', 'Delete the selected shape (Delete)', ICON.trash, () => h.deleteShape()),
  );
  /** Show what the selection is like: { ff, sz, b, i, u, c, al, list, canShape, canText } (a missing value means mixed). */
  function update(s) {
    const q = (key) => bar.querySelector(`[data-key="${key}"]`), set = (key, on) => q(key)?.classList.toggle('on', !!on);
    for (const k of ['b', 'i', 'u']) set(k, s[k]); for (const al of ['left', 'center', 'right']) set(`al-${al}`, (s.al || 'left') === al); set('bullets', s.list === 'bullet'); set('numbers', s.list === 'number');
    ff.value = FONTS.includes(s.ff) ? s.ff : ''; if (document.activeElement !== sz) sz.value = s.sz ? String(Math.round(s.sz * 10) / 10) : '';
    const sw = (key) => q(key)?.querySelector('.swatch'); if (sw('c')) sw('c').style.background = s.c || '#000000'; if (sw('fill')) sw('fill').style.background = s.fillc || 'transparent'; if (sw('line')) sw('line').style.background = s.linec || 'transparent';
    for (const k of ['b', 'i', 'u', 'c', 'al-left', 'al-center', 'al-right', 'bullets', 'numbers', 'outdent', 'indent', 'size-', 'size+']) { const b = q(k); if (b) b.disabled = !s.canText; } ff.disabled = sz.disabled = !s.canText;
    for (const k of ['fill', 'line', 'del']) { const b = q(k); if (b) b.disabled = !s.canShape; }
    tableState.cell = !!s.tableCell; if (q('table')) q('table').disabled = !s.canTable;
  }
  function history(s) { for (const [k, on] of [['undo', s.canUndo], ['redo', s.canRedo]]) { const b = bar.querySelector(`[data-key="${k}"]`); if (b) { b.disabled = !on; b.setAttribute('aria-disabled', String(!on)); } } }
  history({ canUndo: false, canRedo: false });
  return { bar, update, history, close };
}
