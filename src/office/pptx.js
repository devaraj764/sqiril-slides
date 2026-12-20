// Reading a PowerPoint (.pptx) file: the slides in order, and on each slide its shapes (text boxes, pictures, tables, plain shapes) with where they are, what
// they say and how they look. A .pptx is a zip of XML parts; this reads them as text and changes nothing. Where a shape has no position or size of its own
// (a placeholder on a layout), it is taken from the layout, then the master, as PowerPoint does. Colours and fonts that come from the theme are resolved.
import { unzip } from './extract.js';

export const EMU = 12700; // English Metric Units in a point
export const PRES = 'ppt/presentation.xml';
const unesc = (s) => String(s).replace(/&#x([0-9a-fA-F]+);|&#(\d+);/g, (m, h, d) => { const c = h ? parseInt(h, 16) : Number(d); return c > 0 && c < 0x110000 ? String.fromCodePoint(c) : ''; }).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
export const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const attr = (x, n) => new RegExp(`(?:^|[\\s<])${n}="([^"]*)"`).exec(x || '')?.[1];
const num = (v) => (v === undefined ? undefined : Number(v));

/* ---------- the package ---------- */

/** The parts of a .pptx as { all: { name: Buffer }, names, xml(name) }. */
export function open(buf) {
  const all = unzip(buf, () => true);
  if (!all[PRES]) throw new Error('This is not a PowerPoint (.pptx) file: it has no presentation.xml.');
  return { all, names: Object.keys(all), xml: (n) => (all[n] ? all[n].toString('utf8') : '') };
}

const dirOf = (p) => p.slice(0, p.lastIndexOf('/') + 1);
export const relsName = (part) => `${dirOf(part)}_rels/${part.slice(part.lastIndexOf('/') + 1)}.rels`;
/** "../media/a.png" read from the part "ppt/slides/slide1.xml" is "ppt/media/a.png". */
export function resolve(part, target) {
  if (target.startsWith('/')) return target.slice(1);
  const out = dirOf(part).split('/').filter(Boolean);
  for (const s of target.split('/')) { if (s === '..') out.pop(); else if (s && s !== '.') out.push(s); }
  return out.join('/');
}
/** The relationships of a part: { id: { type, target (a part name), external } }. */
export function relsOf(pkg, part) {
  const out = {};
  for (const m of pkg.xml(relsName(part)).matchAll(/<Relationship\b([^>]*?)\/?>/g)) {
    const id = attr(m[1], 'Id'), target = attr(m[1], 'Target'); if (!id || target === undefined) continue;
    const external = /TargetMode="External"/.test(m[1]);
    out[id] = { type: (attr(m[1], 'Type') || '').replace(/^.*\//, ''), target: external ? unesc(target) : resolve(part, unesc(target)), external };
  }
  return out;
}

/** The slides in order: [{ id (the number in the slide list), rid, part }]. */
export function slideList(pkg) {
  const pres = pkg.xml(PRES), rels = relsOf(pkg, PRES), out = [];
  for (const m of (/<p:sldIdLst>([\s\S]*?)<\/p:sldIdLst>/.exec(pres)?.[1] || '').matchAll(/<p:sldId\b([^>]*?)\/?>/g)) {
    const rid = attr(m[1], 'r:id'), r = rels[rid];
    if (r && pkg.all[r.target]) out.push({ id: num(attr(m[1], 'id')), rid, part: r.target });
  }
  return out;
}
export function slideSize(pkg) {
  const m = /<p:sldSz\b([^>]*?)\/?>/.exec(pkg.xml(PRES));
  return { w: (num(attr(m?.[1], 'cx')) || 9144000) / EMU, h: (num(attr(m?.[1], 'cy')) || 6858000) / EMU };
}

/* ---------- colours, fonts and the theme ---------- */

const hex2 = (n) => Math.round(Math.max(0, Math.min(255, n))).toString(16).padStart(2, '0');
function toHsl(r, g, b) {
  r /= 255; g /= 255; b /= 255; const mx = Math.max(r, g, b), mn = Math.min(r, g, b), l = (mx + mn) / 2; let h = 0, s = 0;
  if (mx !== mn) { const d = mx - mn; s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn); h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; }
  return [h, s, l];
}
function fromHsl(h, s, l) {
  if (s === 0) return [l * 255, l * 255, l * 255];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q, f = (t) => { t = (t + 1) % 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; };
  return [f(h + 1 / 3) * 255, f(h) * 255, f(h - 1 / 3) * 255];
}
function modify(hex, mods) {
  let [r, g, b] = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16));
  for (const [name, v] of mods) {
    const k = v / 100000;
    if (name === 'lumMod' || name === 'lumOff') { const [h, s, l] = toHsl(r, g, b); [r, g, b] = fromHsl(h, s, name === 'lumMod' ? Math.min(1, l * k) : Math.min(1, l + k)); }
    else if (name === 'tint') { r = r * k + 255 * (1 - k); g = g * k + 255 * (1 - k); b = b * k + 255 * (1 - k); }
    else if (name === 'shade') { r *= k; g *= k; b *= k; }
  }
  return `#${hex2(r)}${hex2(g)}${hex2(b)}`;
}
/** The theme of a master: { colors: { dk1 .. folHlink }, major, minor, map: { bg1: 'lt1', .. } }. */
function themeOf(pkg, masterPart) {
  const rels = relsOf(pkg, masterPart), tp = Object.values(rels).find((r) => r.type === 'theme')?.target, x = tp ? pkg.xml(tp) : '';
  const colors = {};
  for (const m of (/<a:clrScheme\b[^>]*>([\s\S]*?)<\/a:clrScheme>/.exec(x)?.[1] || '').matchAll(/<a:(dk1|lt1|dk2|lt2|accent[1-6]|hlink|folHlink)>([\s\S]*?)<\/a:\1>/g)) {
    const c = /<a:srgbClr\s+val="([0-9a-fA-F]{6})"/.exec(m[2])?.[1] || /<a:sysClr\b[^>]*lastClr="([0-9a-fA-F]{6})"/.exec(m[2])?.[1]; if (c) colors[m[1]] = `#${c}`;
  }
  const font = (kind) => /<a:latin\s+typeface="([^"]*)"/.exec(new RegExp(`<a:${kind}Font>([\\s\\S]*?)</a:${kind}Font>`).exec(x)?.[1] || '')?.[1];
  const cm = /<p:clrMap\b([^>]*?)\/?>/.exec(pkg.xml(masterPart))?.[1] || '', map = {};
  for (const k of ['bg1', 'tx1', 'bg2', 'tx2']) map[k] = attr(cm, k) || { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' }[k];
  return { colors, major: font('major'), minor: font('minor'), map };
}
/** The colour in the XML of a fill (a:srgbClr, a:schemeClr, a:prstClr or a:sysClr, with its tints), as #rrggbb, or null. */
function colorIn(x, th) {
  const m = /<a:(srgbClr|schemeClr|prstClr|sysClr)\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:\1>)/.exec(x || ''); if (!m) return null;
  let hex;
  if (m[1] === 'srgbClr') hex = `#${attr(m[2], 'val')}`;
  else if (m[1] === 'sysClr') hex = `#${attr(m[2], 'lastClr') || '000000'}`;
  else if (m[1] === 'prstClr') hex = { black: '#000000', white: '#ffffff', red: '#ff0000', green: '#008000', blue: '#0000ff', yellow: '#ffff00' }[attr(m[2], 'val')] || '#000000';
  else { const v = attr(m[2], 'val'), name = th.map[v] || v; hex = th.colors[name] || (v === 'phClr' ? null : '#000000'); }
  if (!hex || !/^#[0-9a-fA-F]{6}$/.test(hex)) return null;
  const mods = [...(m[3] || '').matchAll(/<a:(lumMod|lumOff|tint|shade)\s+val="(-?\d+)"/g)].map((k) => [k[1], Number(k[2])]);
  return mods.length ? modify(hex, mods) : hex.toLowerCase();
}
const fontName = (f, th) => (f === '+mj-lt' ? th.major : f === '+mn-lt' ? th.minor : f);

/* ---------- shapes ---------- */

const TOP = /<p:(sp|pic|graphicFrame|grpSp|cxnSp)\b|<\/p:(sp|pic|graphicFrame|grpSp|cxnSp)>/g;
/** The top-level shapes inside a shape tree: [{ tag, start, end }]. Shapes inside a group belong to the group. */
export function shapeSlices(xml) {
  const tree = /<p:spTree>/.exec(xml); if (!tree) return [];
  const from = tree.index, to = xml.indexOf('</p:spTree>', from), out = [];
  let depth = 0, begin = -1, tag = '';
  TOP.lastIndex = from;
  for (let m; (m = TOP.exec(xml)) && (to < 0 || m.index < to); ) {
    if (m[1]) { const selfClose = /\/>$/.test(/^<[^>]*>/.exec(xml.slice(m.index, m.index + 600))?.[0] || ''); if (selfClose) { if (depth === 0) out.push({ tag: m[1], start: m.index, end: xml.indexOf('>', m.index) + 1 }); continue; } if (depth++ === 0) { begin = m.index; tag = m[1]; } }
    else if (--depth === 0) { out.push({ tag, start: begin, end: m.index + m[0].length }); }
    if (depth < 0) depth = 0;
  }
  return out;
}

/** { type, idx } of a placeholder, or null. */
export function placeholder(sx) { const m = /<p:ph\b([^>]*?)\/?>/.exec(sx); return m ? { type: attr(m[1], 'type') || 'body', idx: attr(m[1], 'idx') } : null; }
const PHBASE = { ctrTitle: 'title', subTitle: 'body', title: 'title', body: 'body' };
export const phKind = (t) => PHBASE[t] || t;

function xfrmOf(sx) {
  const m = /<a:xfrm\b([^>]*)>([\s\S]*?)<\/a:xfrm>/.exec(sx) || /<p:xfrm\b([^>]*)>([\s\S]*?)<\/p:xfrm>/.exec(sx); if (!m) return null;
  const off = /<a:off\s+x="(-?\d+)"\s+y="(-?\d+)"/.exec(m[2]), ext = /<a:ext\s+cx="(\d+)"\s+cy="(\d+)"/.exec(m[2]); if (!off || !ext) return null;
  return { x: +off[1] / EMU, y: +off[2] / EMU, w: +ext[1] / EMU, h: +ext[2] / EMU, ...(num(attr(m[1], 'rot')) ? { rot: num(attr(m[1], 'rot')) / 60000 } : {}), ...(/flipH="1"/.test(m[1]) ? { flipH: true } : {}), ...(/flipV="1"/.test(m[1]) ? { flipV: true } : {}) };
}
/** The shape's own spPr (without its text), where fill, line, geometry and position live. */
const sppr = (sx) => /<p:spPr\b[^>]*?(?:\/>|>([\s\S]*?)<\/p:spPr>)/.exec(sx)?.[1] ?? '';

function fillOf(sx, th) {
  const sp = sppr(sx).replace(/<a:ln\b[\s\S]*?<\/a:ln>/, '');
  if (/<a:noFill\s*\/>/.test(sp)) return 'none';
  const solid = /<a:solidFill>([\s\S]*?)<\/a:solidFill>/.exec(sp); if (solid) return colorIn(solid[1], th);
  const grad = /<a:gradFill\b[\s\S]*?<a:gs\b[\s\S]*?>([\s\S]*?)<\/a:gs>/.exec(sp); if (grad) return colorIn(grad[1], th);
  const ref = /<a:fillRef\s+idx="(\d+)"[^>]*>([\s\S]*?)<\/a:fillRef>/.exec(sx); if (ref && ref[1] !== '0') return colorIn(ref[2], th);
  return null;
}
function lineOf(sx, th) {
  const ln = /<a:ln\b([^>]*)(?:\/>|>([\s\S]*?)<\/a:ln>)/.exec(sppr(sx));
  if (ln) {
    if (/<a:noFill\s*\/>/.test(ln[2] || '')) return { c: 'none' };
    const c = colorIn(/<a:solidFill>([\s\S]*?)<\/a:solidFill>/.exec(ln[2] || '')?.[1], th);
    if (c) return { c, w: (num(attr(ln[1], 'w')) || 12700) / EMU };
  }
  const ref = /<a:lnRef\s+idx="(\d+)"[^>]*>([\s\S]*?)<\/a:lnRef>/.exec(sx); if (ref && ref[1] !== '0') { const c = colorIn(ref[2], th); if (c) return { c, w: 1 }; }
  return null;
}

/* ---------- text ---------- */

const RUN = /<a:r(?:\s[^>]*)?>[\s\S]*?<\/a:r>|<a:br\b[^>]*?(?:\/>|>[\s\S]*?<\/a:br>)|<a:fld\b[\s\S]*?<\/a:fld>/g;
/** The paragraphs of a text body: [{ xml, start, end }] as slices of the given XML. */
export function paraSlices(xml) {
  const out = [];
  for (const m of xml.matchAll(/<a:p(?:\s[^>]*)?\/>|<a:p(?:\s[^>]*)?>[\s\S]*?<\/a:p>/g)) out.push({ start: m.index, end: m.index + m[0].length, xml: m[0] });
  return out;
}
const textOfRun = (r) => unesc([...r.matchAll(/<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>|<a:t\s*\/>/g)].map((t) => t[1] ?? '').join(''));
/** A paragraph as its pieces: { head (open tag and its properties), atoms: [{ xml, text, fixed }], tail (the end mark, close tag) }. A line break or a field is fixed text. */
export function paraParts(px) {
  const open = /^<a:p(?:\s[^>]*)?>/.exec(px)?.[0]; if (!open) return { head: '<a:p>', atoms: [], tail: '</a:p>', empty: true };
  const inner = px.slice(open.length, px.length - '</a:p>'.length);
  const ppr = /^\s*(?:<a:pPr\b[^>]*?\/>|<a:pPr\b[\s\S]*?<\/a:pPr>)/.exec(inner)?.[0] || '', rest = inner.slice(ppr.length);
  const end = /(?:<a:endParaRPr\b[^>]*?\/>|<a:endParaRPr\b[\s\S]*?<\/a:endParaRPr>)\s*$/.exec(rest)?.[0] || '', body = rest.slice(0, rest.length - end.length);
  const atoms = [...body.matchAll(RUN)].map((m) => (m[0].startsWith('<a:r') && !m[0].startsWith('<a:br') ? { xml: m[0], text: textOfRun(m[0]), fixed: false } : m[0].startsWith('<a:br') ? { xml: m[0], text: '\u000b', fixed: true } : { xml: m[0], text: textOfRun(m[0]), fixed: true }));
  return { head: open + ppr, atoms, tail: end + '</a:p>' };
}
export const paraText = (px) => paraParts(px).atoms.map((a) => a.text).join('');

function lstOf(x, th) { // <a:lstStyle> levels: { 1: { sz, b, i, c, ff, al, marL, indent, bu } }
  const out = {};
  for (const m of (/<a:lstStyle>([\s\S]*?)<\/a:lstStyle>/.exec(x)?.[1] ?? x).matchAll(/<a:lvl(\d)pPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:lvl\1pPr>)/g)) {
    const d = /<a:defRPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:defRPr>)/.exec(m[3] || ''), L = {};
    if (attr(m[2], 'algn')) L.al = attr(m[2], 'algn'); if (attr(m[2], 'marL') !== undefined) L.marL = +attr(m[2], 'marL') / EMU; if (attr(m[2], 'indent') !== undefined) L.indent = +attr(m[2], 'indent') / EMU;
    if (/<a:buNone\s*\/>/.test(m[3] || '')) L.bu = 'none'; else if (/<a:buAutoNum\b/.test(m[3] || '')) L.bu = 'num'; else { const ch = /<a:buChar\s+char="([^"]*)"/.exec(m[3] || '')?.[1]; if (ch) L.bu = unesc(ch); }
    if (d) { if (attr(d[1], 'sz')) L.sz = +attr(d[1], 'sz') / 100; if (attr(d[1], 'b') !== undefined) L.b = attr(d[1], 'b') === '1'; if (attr(d[1], 'i') !== undefined) L.i = attr(d[1], 'i') === '1';
      const c = colorIn(/<a:solidFill>([\s\S]*?)<\/a:solidFill>/.exec(d[2] || '')?.[1], th); if (c) L.c = c; const ff = /<a:latin\s+typeface="([^"]*)"/.exec(d[2] || '')?.[1]; if (ff) L.ff = fontName(ff, th); }
    out[m[1]] = L;
  }
  return out;
}

function runLook(rx, th) { // what one run says about itself
  const m = /<a:rPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:rPr>)/.exec(rx), f = {}; if (!m) return f;
  if (attr(m[1], 'sz')) f.sz = +attr(m[1], 'sz') / 100; if (attr(m[1], 'b') !== undefined) f.b = attr(m[1], 'b') === '1'; if (attr(m[1], 'i') !== undefined) f.i = attr(m[1], 'i') === '1';
  if (attr(m[1], 'u') !== undefined) f.u = attr(m[1], 'u') !== 'none'; if (attr(m[1], 'strike') !== undefined) f.s = attr(m[1], 'strike') !== 'noStrike';
  if (attr(m[1], 'baseline') && Number(attr(m[1], 'baseline')) !== 0) f.va = Number(attr(m[1], 'baseline')) > 0 ? 'sup' : 'sub';
  const c = colorIn(/<a:solidFill>([\s\S]*?)<\/a:solidFill>/.exec(m[2] || '')?.[1], th); if (c) f.c = c;
  const ff = /<a:latin\s+typeface="([^"]*)"/.exec(m[2] || '')?.[1]; if (ff) f.ff = fontName(ff, th);
  return f;
}

/** The paragraphs of a shape's text body for drawing: text, level, alignment, bullet, indents and each run's own look filled in from the master and layout. */
function paragraphsOf(tx, base, own, th) {
  const out = [];
  for (const p of paraSlices(tx)) {
    const lvl = Math.min(8, Math.max(0, num(attr(/^<a:p(?:\s[^>]*)?>\s*<a:pPr\b([^>]*)/.exec(p.xml)?.[1] || '', 'lvl')) || 0)), L = { ...(base[lvl + 1] || {}), ...(own[lvl + 1] || {}) };
    const pp = /<a:pPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:pPr>)/.exec(p.xml), q = {};
    if (pp) { if (attr(pp[1], 'algn')) q.al = attr(pp[1], 'algn'); if (attr(pp[1], 'marL') !== undefined) q.marL = +attr(pp[1], 'marL') / EMU; if (attr(pp[1], 'indent') !== undefined) q.indent = +attr(pp[1], 'indent') / EMU;
      if (/<a:buNone\s*\/>/.test(pp[2] || '')) q.bu = 'none'; else if (/<a:buAutoNum\b/.test(pp[2] || '')) q.bu = 'num'; else { const ch = /<a:buChar\s+char="([^"]*)"/.exec(pp[2] || '')?.[1]; if (ch) q.bu = unesc(ch); } }
    const P = { ...L, ...q }, parts = paraParts(p.xml);
    const runs = parts.atoms.map((a) => ({ text: a.text === '\u000b' ? '\n' : a.text, f: { ...(a.xml.startsWith('<a:br') ? {} : {}), sz: L.sz, b: L.b, i: L.i, c: L.c, ff: L.ff, ...runLook(a.xml, th) } }));
    const endSz = num(attr(/<a:endParaRPr\b([^>]*)/.exec(parts.tail)?.[1] || '', 'sz'));
    out.push({ text: parts.atoms.map((a) => a.text).join(''), lvl, ...(P.al ? { al: P.al } : {}), ...(P.bu && P.bu !== 'none' ? { bu: P.bu } : {}), ...(P.marL ? { marL: P.marL } : {}), ...(P.indent ? { indent: P.indent } : {}), ...(endSz ? { endSz: endSz / 100 } : {}), runs: runs.map((r) => ({ text: r.text, f: Object.fromEntries(Object.entries(r.f).filter(([, v]) => v !== undefined)) })) });
  }
  return out;
}

/* ---------- a slide with its layout and master ---------- */

function cache(pkg) {
  if (pkg._c) return pkg._c;
  const c = pkg._c = { themes: new Map(), parts: new Map() };
  c.theme = (master) => { if (!c.themes.has(master)) c.themes.set(master, themeOf(pkg, master)); return c.themes.get(master); };
  c.part = (name) => { if (!c.parts.has(name)) c.parts.set(name, pkg.xml(name)); return c.parts.get(name); };
  return c;
}

/** Where the layout and master of a slide are: { layout, master } (part names; null when the file has none). */
function chainOf(pkg, slidePart) {
  const layout = Object.values(relsOf(pkg, slidePart)).find((r) => r.type === 'slideLayout')?.target || null;
  const master = layout ? Object.values(relsOf(pkg, layout)).find((r) => r.type === 'slideMaster')?.target || null : null;
  return { layout, master };
}
const bgOf = (x, th) => {
  const bg = /<p:bg>([\s\S]*?)<\/p:bg>/.exec(x)?.[1]; if (!bg) return null;
  const solid = /<a:solidFill>([\s\S]*?)<\/a:solidFill>/.exec(bg)?.[1]; if (solid) return colorIn(solid, th);
  const ref = /<p:bgRef\b[^>]*>([\s\S]*?)<\/p:bgRef>/.exec(bg)?.[1]; if (ref) return colorIn(ref, th);
  const grad = /<a:gradFill\b[\s\S]*?<a:gs\b[\s\S]*?>([\s\S]*?)<\/a:gs>/.exec(bg)?.[1]; return grad ? colorIn(grad, th) : null;
};
const nameOf = (x) => unesc(/<p:cSld\b[^>]*\sname="([^"]*)"/.exec(x)?.[1] || '');

/** One shape (an element of a shape tree) as the editor and the Copilot see it. */
function describe(pkg, part, sx, tag, ctx) {
  const { th, layoutPh, masterPh, masterStyles, back } = ctx;
  const nv = /<p:cNvPr\b([^>]*?)\/?>/.exec(sx)?.[1] || '', ph = placeholder(sx);
  const s = { id: num(attr(nv, 'id')), name: unesc(attr(nv, 'name') || ''), kind: tag === 'pic' ? 'pic' : tag === 'graphicFrame' ? (/<a:tbl>/.test(sx) ? 'table' : 'other') : tag === 'grpSp' ? 'group' : tag === 'cxnSp' ? 'line' : 'shape' };
  if (attr(nv, 'descr')) s.alt = unesc(attr(nv, 'descr'));
  if (ph) s.ph = ph.type;
  let box = xfrmOf(sx);
  if (!box && ph) { const key = (p) => (ph.idx !== undefined && p.idx === ph.idx) || (p.idx === undefined && ph.idx === undefined && phKind(p.type) === phKind(ph.type)); const same = (p) => phKind(p.type) === phKind(ph.type), hit = layoutPh.find((p) => key(p) && p.box) || layoutPh.find((p) => same(p) && p.box) || masterPh.find((p) => same(p) && p.box); box = hit?.box || null; }
  if (box) Object.assign(s, { x: round(box.x), y: round(box.y), w: round(box.w), h: round(box.h) }, box.rot ? { rot: box.rot } : {}, box.flipH ? { flipH: true } : {}, box.flipV ? { flipV: true } : {});
  const geom = /<a:prstGeom\s+prst="([^"]*)"/.exec(sx)?.[1]; if (geom && geom !== 'rect') s.geom = geom;
  if (tag === 'sp' || tag === 'cxnSp') { const f = fillOf(sx, th), l = lineOf(sx, th); if (f) s.fill = f; if (l) s.line = l; }
  if (tag === 'pic') { const rid = attr(/<a:blip\b([^>]*)/.exec(sx)?.[1] || '', 'r:embed'), t = relsOf(pkg, part)[rid]; if (t && !t.external) s.media = t.target; }
  if (tag === 'sp') {
    const tx = /<p:txBody>([\s\S]*?)<\/p:txBody>/.exec(sx)?.[1];
    if (tx !== undefined) {
      const kind = ph ? (phKind(ph.type) === 'title' ? 'title' : 'body') : 'other', lph = ph && (layoutPh.find((p) => (ph.idx !== undefined && p.idx === ph.idx) || (p.idx === undefined && phKind(p.type) === phKind(ph.type))) || null);
      const base = { ...(masterStyles[kind] || {}) }; for (const k of Object.keys(lph?.lst || {})) base[k] = { ...(base[k] || {}), ...lph.lst[k] };
      const body = /<a:bodyPr\b([^>]*?)(?:\/>|>)/.exec(tx)?.[1] || '', anchor = attr(body, 'anchor') || (kind === 'title' ? 'ctr' : undefined);
      s.paras = paragraphsOf(tx, base, lstOf(tx, th), th); s.text = s.paras.map((p) => p.text).join('\n');
      if (anchor && anchor !== 't') s.anchor = anchor; if (/<a:normAutofit\b/.test(tx)) { const fs = num(attr(/<a:normAutofit\b([^>]*)/.exec(tx)[1], 'fontScale')); if (fs) s.scale = fs / 100000; }
      for (const [k, side] of [['lIns', 'l'], ['tIns', 't'], ['rIns', 'r'], ['bIns', 'b']]) if (attr(body, k) !== undefined) (s.ins ||= {})[side] = +attr(body, k) / EMU;
      if (/\swrap="none"/.test(body)) s.nowrap = true;
    }
    if (back && ph) s.skip = true; // a placeholder on a layout or master is the template of the slide, not a part of it
  }
  if (tag === 'graphicFrame' && s.kind === 'table') {
    const grid = [...(/<a:tblGrid>([\s\S]*?)<\/a:tblGrid>/.exec(sx)?.[1] || '').matchAll(/<a:gridCol\s+w="(\d+)"/g)].map((g) => round(+g[1] / EMU));
    const rows = [...sx.matchAll(/<a:tr\s+h="(\d+)"[^>]*>([\s\S]*?)<\/a:tr>/g)].map((r) => ({ h: round(+r[1] / EMU), cells: [...r[2].matchAll(/<a:tc\b([^>]*)>([\s\S]*?)<\/a:tc>/g)].map((c) => ({ text: paraSlices(c[2]).map((p) => paraText(p.xml)).join('\n'), ...(attr(c[1], 'gridSpan') ? { span: +attr(c[1], 'gridSpan') } : {}), ...(attr(c[1], 'rowSpan') ? { rowSpan: +attr(c[1], 'rowSpan') } : {}), ...(attr(c[1], 'hMerge') ? { hMerge: true } : {}), ...(attr(c[1], 'vMerge') ? { vMerge: true } : {}), ...(colorIn(/<a:tcPr\b[\s\S]*?<a:solidFill>([\s\S]*?)<\/a:solidFill>/.exec(c[2])?.[1], th) ? { fill: colorIn(/<a:tcPr\b[\s\S]*?<a:solidFill>([\s\S]*?)<\/a:solidFill>/.exec(c[2])[1], th) } : {}) })) }));
    s.table = { grid, rows }; s.text = rows.map((r) => r.cells.map((c) => c.text).join(' | ')).join('\n');
  }
  if (tag === 'grpSp') s.text = [...sx.matchAll(/<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/g)].map((t) => unesc(t[1])).join(' ');
  if (tag === 'graphicFrame' && s.kind === 'other') s.what = /chart/.test(sx) ? 'chart' : /dgm|diagram/.test(sx) ? 'SmartArt diagram' : 'object';
  return s;
}
const round = (n) => Math.round(n * 100) / 100;

/** The placeholders of a layout or master with their positions and text styles, to give a slide's own placeholders what they do not say. */
function templatePh(pkg, part, th) {
  if (!part) return [];
  const x = cache(pkg).part(part), out = [];
  for (const sl of shapeSlices(x)) { const sx = x.slice(sl.start, sl.end), ph = placeholder(sx); if (ph) out.push({ ...ph, box: xfrmOf(sx), lst: lstOf(/<p:txBody>([\s\S]*?)<\/p:txBody>/.exec(sx)?.[1] || '', th) }); }
  return out;
}
function masterStyles(pkg, master, th) {
  const x = master ? cache(pkg).part(master) : '', get = (tag) => lstOf(/<p:txStyles>[\s\S]*?<p:${tag}>([\s\S]*?)<\/p:${tag}>/.exec(x)?.[1] ?? '', th);
  const re = (tag) => lstOf(new RegExp(`<p:${tag}>([\\s\\S]*?)</p:${tag}>`).exec(x)?.[1] ?? '', th);
  void get; return { title: re('titleStyle'), body: re('bodyStyle'), other: re('otherStyle') };
}

/** The picture behind a slide: the shapes of its master and layout that are not placeholders, drawn first. */
function backShapes(pkg, part, th, showMaster) {
  const out = [];
  for (const p of [showMaster ? part.master : null, part.layout]) {
    if (!p) continue;
    const x = cache(pkg).part(p), ctx = { th, layoutPh: [], masterPh: [], masterStyles: { title: {}, body: {}, other: {} }, back: true };
    for (const sl of shapeSlices(x)) { const sx = x.slice(sl.start, sl.end); if (placeholder(sx)) continue; const s = describe(pkg, p, sx, sl.tag, ctx); if (s.x === undefined) continue; out.push({ ...s, back: true }); }
  }
  return out;
}

/** The whole deck: { size: { w, h } (points), slides: [{ n, id, part, layout, bg, shapes, back, notes }], layouts: [names] }. */
export function model(buf) {
  const pkg = open(buf), size = slideSize(pkg), list = slideList(pkg), c = cache(pkg), slides = [];
  for (const [k, sl] of list.entries()) {
    const sx = c.part(sl.part), chain = chainOf(pkg, sl.part), th = chain.master ? c.theme(chain.master) : themeOf(pkg, ''), lx = chain.layout ? c.part(chain.layout) : '';
    const ctx = { th, layoutPh: templatePh(pkg, chain.layout, th), masterPh: templatePh(pkg, chain.master, th), masterStyles: masterStyles(pkg, chain.master, th) };
    const shapes = shapeSlices(sx).map((s) => describe(pkg, sl.part, sx.slice(s.start, s.end), s.tag, ctx));
    const showMaster = !/<p:sld\b[^>]*showMasterSp="0"/.test(sx) && !/<p:sldLayout\b[^>]*showMasterSp="0"/.test(lx);
    const notesPart = Object.values(relsOf(pkg, sl.part)).find((r) => r.type === 'notesSlide')?.target;
    let notes = ''; if (notesPart) { const nx = c.part(notesPart); for (const s of shapeSlices(nx)) { const t = nx.slice(s.start, s.end), ph = placeholder(t); if (ph && ph.type === 'body') notes = paraSlices(t).map((p) => paraText(p.xml)).join('\n'); } }
    slides.push({ n: k + 1, id: sl.id, part: sl.part, layout: nameOf(lx) || undefined, bg: bgOf(sx, th) || bgOf(lx, th) || (chain.master ? bgOf(c.part(chain.master), th) : null) || '#ffffff', shapes, back: backShapes(pkg, chain, th, showMaster), notes });
  }
  const layouts = layoutList(pkg).map((l) => l.name);
  return { size, slides, layouts };
}

/** The layouts a new slide can be made from: [{ part, name, master }]. */
export function layoutList(pkg) {
  const out = [];
  for (const r of Object.values(relsOf(pkg, PRES))) if (r.type === 'slideMaster') {
    const mx = pkg.xml(r.target), mrels = relsOf(pkg, r.target);
    for (const m of mx.matchAll(/<p:sldLayoutId\b[^>]*r:id="([^"]*)"/g)) { const t = mrels[m[1]]?.target; if (t && pkg.all[t]) out.push({ part: t, name: nameOf(pkg.xml(t)) || t.replace(/^.*\//, ''), master: r.target }); }
  }
  return out;
}
/** What a layout has: the kinds of placeholders it offers. */
export const placeholdersOf = (pkg, layoutPart) => shapeSlices(pkg.xml(layoutPart)).map((s) => placeholder(pkg.xml(layoutPart).slice(s.start, s.end))).filter(Boolean);

export { unesc, attr };
