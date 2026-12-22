// Drawing a slide: the shapes of the model as absolutely placed elements in points, with their text, pictures, tables and fills. It makes no changes and
// reads nothing from the file itself: the model comes from the app's tool, pictures through `load(part)`. Used for the big slide and the thumbnails alike.
const el = (tag, props = {}, ...kids) => { const e = Object.assign(document.createElement(tag), props); for (const k of kids) e.append(k); return e; };
export const FONT = (n) => `"${n}", ${/calibri/i.test(n) ? 'Carlito, ' : ''}${/times|georgia|cambria|garamond|palatino|book|serif/i.test(n) && !/sans/i.test(n) ? 'serif' : /courier|mono|consolas/i.test(n) ? 'monospace' : 'sans-serif'}`;
const ALIGN = { l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'justify' };
const CLIP = { triangle: 'polygon(50% 0, 100% 100%, 0 100%)', diamond: 'polygon(50% 0, 100% 50%, 50% 100%, 0 50%)', rightArrow: 'polygon(0 25%, 60% 25%, 60% 0, 100% 50%, 60% 100%, 60% 75%, 0 75%)', star5: 'polygon(50% 0, 61% 35%, 98% 35%, 68% 57%, 79% 91%, 50% 70%, 21% 91%, 32% 57%, 2% 35%, 39% 35%)' };

export function runCss(f = {}, scale = 1) {
  const css = [];
  if (f.ff) css.push(`font-family:${FONT(f.ff)}`); if (f.sz) css.push(`font-size:${Math.round(f.sz * scale * 100) / 100}pt`); if (f.c) css.push(`color:${f.c}`);
  css.push(`font-weight:${f.b ? 700 : 400}`); if (f.i) css.push('font-style:italic');
  const deco = [f.u && 'underline', f.s && 'line-through'].filter(Boolean).join(' '); if (deco) css.push(`text-decoration:${deco}`);
  if (f.va === 'sup') css.push('vertical-align:super;font-size:smaller'); if (f.va === 'sub') css.push('vertical-align:sub;font-size:smaller');
  return css.join(';');
}
const topSize = (p) => p.runs.find((r) => r.f.sz)?.f.sz || p.endSz || 18;

/** One paragraph of a text shape, editable when `edit` is true. The bullet is a CSS pseudo-element, so it is not part of the text. */
export function paraEl(p, i, s, { number }) {
  const d = el('div', { className: 'p' }); d.dataset.p = String(i);
  const sc = s.scale || 1;
  d.style.cssText = `text-align:${ALIGN[p.al] || 'left'};font-size:${topSize(p) * sc}pt;${p.marL ? `padding-left:${p.marL}pt;` : ''}${p.indent ? `text-indent:${p.indent}pt;` : ''}${p.runs.length ? '' : `min-height:${topSize(p) * sc * 1.2}pt;`}`;
  if (p.bu) d.dataset.bu = p.bu === 'num' ? `${number}.` : p.bu;
  for (const r of p.runs) {
    if (r.text === '\n') { d.append(el('br')); continue; }
    d.append(el('span', { textContent: r.text, style: runCss(r.f, sc) }));
  }
  return d;
}

function tableEl(s, o) {
  const t = el('table', { className: 'tbl' }); t.append(el('colgroup', {}, ...s.table.grid.map((w) => { const c = el('col'); c.style.width = `${w}pt`; return c; })));
  s.table.rows.forEach((row, r) => {
    const tr = el('tr'); tr.style.height = `${row.h}pt`;
    row.cells.forEach((c, k) => {
      if (c.hMerge || c.vMerge) return;
      const td = el('td', { textContent: c.text }); td.dataset.r = String(r + 1); td.dataset.c = String(k + 1); if (c.span) td.colSpan = c.span; if (c.rowSpan) td.rowSpan = c.rowSpan; if (c.fill) td.style.background = c.fill;
      if (o.interactive) td.contentEditable = 'plaintext-only'; tr.append(td);
    });
    t.append(tr);
  });
  return t;
}

/** A shape as an element. */
export function shapeEl(s, o) {
  const d = el('div', { className: `sh k-${s.kind}${s.ph ? ' ph' : ''}${o.marked?.has(s.id) ? ' marked' : ''}${s.back ? ' back' : ''}` }); d.dataset.id = String(s.id); d.dataset.testid = `slides-shape-${s.id}`;
  if (s.x === undefined) { d.hidden = true; return d; }
  d.style.cssText = `left:${s.x}pt;top:${s.y}pt;width:${s.w}pt;height:${s.h}pt;${s.rot ? `transform:rotate(${s.rot}deg);` : ''}${s.flipH || s.flipV ? `scale:${s.flipH ? -1 : 1} ${s.flipV ? -1 : 1};` : ''}`;
  d.title = '';
  if (s.kind === 'pic') {
    const im = el('img', { alt: s.alt || 'Picture', draggable: false }); if (s.media) o.load(s.media).then((src) => { if (src) im.src = src; else d.classList.add('missing'); }); d.append(im); return d;
  }
  if (s.kind === 'table') { d.append(tableEl(s, o)); return d; }
  if (s.kind === 'other' || s.kind === 'group') { d.classList.add('opaque'); d.append(el('span', { className: 'what', textContent: s.kind === 'group' ? `Group${s.text ? `: ${s.text.slice(0, 80)}` : ''}` : `${s.what || 'Object'} (kept as it is)` })); return d; }
  if (s.kind === 'line' || s.geom === 'line') {
    const ns = 'http://www.w3.org/2000/svg', svg = document.createElementNS(ns, 'svg'), ln = document.createElementNS(ns, 'line');
    svg.setAttribute('width', '100%'); svg.setAttribute('height', '100%'); svg.setAttribute('preserveAspectRatio', 'none'); svg.setAttribute('viewBox', `0 0 ${Math.max(s.w, 0.01)} ${Math.max(s.h, 0.01)}`);
    ln.setAttribute('x1', '0'); ln.setAttribute('y1', '0'); ln.setAttribute('x2', String(s.w)); ln.setAttribute('y2', String(s.h)); ln.setAttribute('stroke', s.line?.c && s.line.c !== 'none' ? s.line.c : '#444'); ln.setAttribute('stroke-width', String(s.line?.w || 1)); svg.append(ln); d.append(svg); return d;
  }
  if (s.fill && s.fill !== 'none') d.style.background = s.fill;
  if (s.line && s.line.c !== 'none') d.style.border = `${Math.max(0.5, s.line.w || 1)}pt solid ${s.line.c}`;
  if (s.geom === 'roundRect') d.style.borderRadius = `${Math.min(s.w, s.h) * 0.16}pt`; else if (s.geom === 'ellipse') d.style.borderRadius = '50%'; else if (CLIP[s.geom]) { d.style.clipPath = CLIP[s.geom]; }
  if (s.paras) {
    const ins = s.ins || {}, txt = el('div', { className: 'txt' });
    txt.style.cssText = `padding:${ins.t ?? 3.6}pt ${ins.r ?? 7.2}pt ${ins.b ?? 3.6}pt ${ins.l ?? 7.2}pt;justify-content:${s.anchor === 'ctr' ? 'center' : s.anchor === 'b' ? 'flex-end' : 'flex-start'};${s.nowrap ? 'white-space:pre;' : ''}`;
    const count = {}; // numbered paragraphs count on from the one before at the same level
    s.paras.forEach((p, i) => { let n = 0; if (p.bu === 'num') { count[p.lvl] = (count[p.lvl] || 0) + 1; n = count[p.lvl]; } else for (const k of Object.keys(count)) if (Number(k) >= p.lvl) delete count[k]; txt.append(paraEl(p, i, s, { number: n })); });
    if (!s.paras.length) txt.append(paraEl({ text: '', runs: [], lvl: 0 }, 0, s, { number: 0 }));
    d.append(txt); d.dataset.text = '1';
  }
  return d;
}

/** A whole slide, `size.w` by `size.h` points: its background, the master's decoration, then its shapes. o: { load(part), marked: Set of ids, interactive }. */
export function slideEl(slide, size, o) {
  const d = el('div', { className: 'slide' }); d.style.cssText = `width:${size.w}pt;height:${size.h}pt;background:${slide.bg || '#fff'}`;
  for (const b of slide.back || []) d.append(shapeEl(b, { ...o, interactive: false, marked: null }));
  for (const s of slide.shapes) d.append(shapeEl(s, o));
  return d;
}
export const PX = 96 / 72; // CSS pixels in a point
