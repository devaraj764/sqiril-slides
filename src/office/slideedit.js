// Changing a PowerPoint (.pptx) file by patching its XML as text. What an edit does not touch stays byte for byte: layouts, masters, themes, animations,
// charts, and the formatting of every word that did not change. Slides are numbered from 1 as in the editor; every number in one call means the slides
// as they were before the call (so a delete never shifts a later edit); shapes are named by their id, which stays with them.
import { zip } from './office.js';
import { alignOn, isUrl, linkShape, linkText, reorder, setBackground } from './slideextra.js';
import { attr, esc, layoutList, model, open, paraParts, paraSlices, paraText, placeholder, PRES, relsName, relsOf, shapeSlices, slideList, slideSize, EMU, unesc } from './pptx.js';

const MIME = { png: 'image/png', jpg: 'image/jpeg', gif: 'image/gif' };
const T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = { slide: 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml', notes: 'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml' };
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const MAX_TEXT = 20000, MAX_PICTURE = 8 * 1024 * 1024;
const HEX = /^#[0-9a-fA-F]{6}$/;
const rx = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

/** What a picture file is, from its first bytes: { ext, w, h }, or null (only PNG, JPEG and GIF). */
export function sniff(buf) {
  if (!Buffer.isBuffer(buf) || buf.length < 24) return null;
  let ext, w, h;
  if (buf.readUInt32BE(0) === 0x89504e47 && buf.readUInt32BE(4) === 0x0d0a1a0a) { ext = 'png'; w = buf.readUInt32BE(16); h = buf.readUInt32BE(20); }
  else if (buf.toString('latin1', 0, 4) === 'GIF8') { ext = 'gif'; w = buf.readUInt16LE(6); h = buf.readUInt16LE(8); }
  else if (buf[0] === 0xff && buf[1] === 0xd8) {
    ext = 'jpg';
    for (let i = 2; i + 9 < buf.length; ) {
      if (buf[i] !== 0xff) { i++; continue; } const m = buf[i + 1];
      if (m === 0xff) { i++; continue; }
      if (m >= 0xc0 && m <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(m)) { h = buf.readUInt16BE(i + 5); w = buf.readUInt16BE(i + 7); break; }
      if (m === 0xd8 || (m >= 0xd0 && m <= 0xd7) || m === 0x01) { i += 2; continue; }
      i += 2 + buf.readUInt16BE(i + 2);
    }
  } else return null;
  return w > 0 && h > 0 && w <= 30000 && h <= 30000 ? { ext, w, h } : null;
}

/* ---------- one paragraph's text, changing only what differs ---------- */

const RPR = /<a:rPr\b[^>]*?\/>|<a:rPr\b[^>]*?>[\s\S]*?<\/a:rPr>/;
const setRunText = (rx2, text) => rx2.replace(/<a:t(?:\s[^>]*)?>[\s\S]*?<\/a:t>|<a:t\s*\/>/, `<a:t>${esc(text)}</a:t>`);
const endAsRun = (tail) => { const m = /<a:endParaRPr\b[^>]*?\/>|<a:endParaRPr\b[^>]*?>[\s\S]*?<\/a:endParaRPr>/.exec(tail); return m ? m[0].replace(/^<a:endParaRPr/, '<a:rPr').replace(/<\/a:endParaRPr>$/, '</a:rPr>') : ''; };
const newRuns = (text, rpr) => text.split('\u000b').map((l) => `<a:r>${rpr}<a:t>${esc(l)}</a:t></a:r>`).join('<a:br/>'); // a line break (\v) between lines
function rewrite(parts, next) { // the whole paragraph as one run, in the look of its first run
  const first = parts.atoms.find((a) => !a.fixed), rpr = (first && RPR.exec(first.xml)?.[0]) || endAsRun(parts.tail) || '';
  return parts.head + (next ? newRuns(next, rpr) : '') + parts.tail;
}
/** A paragraph with another text. Only the characters that differ are changed, in the run they are in, so the other words keep their look. */
export function setParaText(px, next) {
  const parts = paraParts(px), old = parts.atoms.map((a) => a.text).join('');
  if (old === next) return px;
  let p = 0; while (p < old.length && p < next.length && old[p] === next[p]) p++;
  let s = 0; while (s < old.length - p && s < next.length - p && old[old.length - 1 - s] === next[next.length - 1 - s]) s++;
  const d0 = p, d1 = old.length - s, ins = next.slice(p, next.length - s);
  let at = 0; const info = parts.atoms.map((a) => { const o = { a, start: at, end: at + a.text.length }; at = o.end; return o; });
  if (info.some((o) => o.a.fixed && o.start < d1 && o.end > d0) || info.some((o) => o.a.fixed && d0 === d1 && o.start < d0 && d0 < o.end) || ins.includes('\u000b')) return rewrite(parts, next);
  const runs = info.filter((o) => !o.a.fixed);
  const anchor = d0 === d1 ? (runs.find((o) => o.start < d0 && d0 <= o.end) || runs[0]) : runs.find((o) => o.start <= d0 && d0 < o.end);
  if (!anchor) return rewrite(parts, next);
  const out = info.map((o) => {
    if (o.a.fixed) return o.a.xml;
    const t = o.a.text, lo = Math.min(t.length, Math.max(0, d0 - o.start)), hi = Math.max(lo, Math.min(t.length, Math.max(0, d1 - o.start)));
    const nt = t.slice(0, lo) + (o === anchor ? ins : '') + t.slice(hi);
    return nt === '' ? '' : nt === t ? o.a.xml : setRunText(o.a.xml, nt);
  });
  return parts.head + out.join('') + parts.tail;
}

/** The text body (the XML of a txBody) with other paragraphs' text: paragraphs are paired by position; more new ones copy the last one's look, fewer remove the rest. */
export function setBodyText(inner, text) {
  const ps = paraSlices(inner), lines = text.split('\n');
  if (!ps.length) return inner + lines.map((l) => `<a:p>${l ? `<a:r><a:t>${esc(l)}</a:t></a:r>` : ''}</a:p>`).join('');
  const lead = inner.slice(0, ps[0].start), last = ps[ps.length - 1], out = lines.map((l, i) => (i < ps.length ? setParaText(ps[i].xml, l) : rewrite(paraParts(last.xml.startsWith('<a:p/>') ? '<a:p></a:p>' : last.xml), l)));
  return lead + out.join('') + inner.slice(last.end);
}
const mapParas = (x, fn) => { const ps = paraSlices(x); let out = '', at = 0; for (const p of ps) { out += x.slice(at, p.start) + fn(p.xml); at = p.end; } return out + x.slice(at); };

/* ---------- looks of a run and a paragraph ---------- */

const CHILD = /<a:(\w+)\b[^>]*?(?:\/>|>[\s\S]*?<\/a:\1>)/g;
const RUN_ORDER = ['ln', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'effectLst', 'effectDag', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'];
const FILL = new Set(['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill']);
const rank = (list, n) => { const i = list.indexOf(n); return i < 0 ? list.length : i; };
const kids = (inner) => [...inner.matchAll(CHILD)].map((m) => ({ name: m[1], xml: m[0] }));

/** What a run's look change is, checked: { attrs, color, font } or a sentence. */
export function checkRun(set) {
  const a = {}; let color, font;
  if (!set || typeof set !== 'object') return 'A format needs "set", like { "b": true, "sz": 24 }.';
  for (const k of Object.keys(set)) if (!['b', 'i', 'u', 's', 'sz', 'c', 'ff', 'va'].includes(k)) return `Unknown look "${k}": use b, i, u, s, sz, c, ff or va.`;
  for (const k of ['b', 'i', 'u', 's']) if (set[k] !== undefined) { if (typeof set[k] !== 'boolean') return `"${k}" must be true or false.`; }
  if (set.b !== undefined) a.b = set.b ? '1' : '0'; if (set.i !== undefined) a.i = set.i ? '1' : '0'; if (set.u !== undefined) a.u = set.u ? 'sng' : 'none'; if (set.s !== undefined) a.strike = set.s ? 'sngStrike' : 'noStrike';
  if (set.sz !== undefined) { if (!(Number.isFinite(set.sz) && set.sz >= 1 && set.sz <= 400)) return '"sz" is a size in points, 1 to 400.'; a.sz = String(Math.round(set.sz * 100)); }
  if (set.va !== undefined) { if (![null, 'sup', 'sub'].includes(set.va)) return '"va" must be "sup", "sub" or null.'; a.baseline = set.va === 'sup' ? '30000' : set.va === 'sub' ? '-25000' : '0'; }
  if (set.c !== undefined) { if (!HEX.test(set.c)) return '"c" is a colour like "#cc0000".'; color = set.c.slice(1).toLowerCase(); }
  if (set.ff !== undefined) { if (typeof set.ff !== 'string' || !/^[\w .-]{1,60}$/.test(set.ff)) return '"ff" is a font name.'; font = set.ff; }
  return { attrs: a, color, font };
}
function patchRpr(rpr, ch) {
  const m = /^<a:rPr\b([^>]*?)(\/>|>([\s\S]*)<\/a:rPr>)$/.exec(rpr || ''), open = m ? m[1] : ' lang="en-US"', inner = m && m[3] ? m[3] : '';
  let attrs = open;
  for (const [k, v] of Object.entries(ch.attrs)) attrs = new RegExp(`\\s${k}="[^"]*"`).test(attrs) ? attrs.replace(new RegExp(`\\s${k}="[^"]*"`), ` ${k}="${v}"`) : `${attrs} ${k}="${v}"`;
  let list = kids(inner);
  if (ch.color) list = [...list.filter((k) => !FILL.has(k.name)), { name: 'solidFill', xml: `<a:solidFill><a:srgbClr val="${ch.color}"/></a:solidFill>` }];
  if (ch.font) list = [...list.filter((k) => k.name !== 'latin'), { name: 'latin', xml: `<a:latin typeface="${esc(ch.font)}"/>` }];
  list.sort((x, y) => rank(RUN_ORDER, x.name) - rank(RUN_ORDER, y.name));
  return list.length ? `<a:rPr${attrs}>${list.map((k) => k.xml).join('')}</a:rPr>` : `<a:rPr${attrs}/>`;
}
/** The paragraph with the characters from..to looking different: the runs are split there and the middle ones get the change. */
export function formatRange(px, from, to, ch) {
  const parts = paraParts(px); let at = 0; const out = [];
  for (const a of parts.atoms) {
    const start = at, end = at + a.text.length; at = end;
    if (a.fixed || end <= from || start >= to || !a.text) { out.push(a.xml); continue; }
    const lo = Math.max(from, start) - start, hi = Math.min(to, end) - start, t = a.text, rpr = RPR.exec(a.xml)?.[0] || '';
    const piece = (txt, look) => (txt ? `<a:r>${look}<a:t>${esc(txt)}</a:t></a:r>` : '');
    out.push(piece(t.slice(0, lo), rpr), piece(t.slice(lo, hi), patchRpr(rpr, ch)), piece(t.slice(hi), rpr));
  }
  return parts.head + out.join('') + parts.tail;
}
const PPR_ORDER = ['lnSpc', 'spcBef', 'spcAft', 'buClrTx', 'buClr', 'buSzTx', 'buSzPct', 'buSzPts', 'buFontTx', 'buFont', 'buNone', 'buAutoNum', 'buChar', 'buBlip', 'tabLst', 'defRPr', 'extLst'];
const BU = new Set(['buNone', 'buAutoNum', 'buChar', 'buBlip', 'buFont', 'buFontTx']);
export function checkPara(set) {
  if (!set || typeof set !== 'object') return 'A paragraph change needs "set", like { "al": "center" }.';
  for (const k of Object.keys(set)) if (!['al', 'bullet', 'lvl'].includes(k)) return `Unknown paragraph setting "${k}": use al, bullet or lvl.`;
  if (set.al !== undefined && !['left', 'center', 'right', 'justify'].includes(set.al)) return '"al" must be left, center, right or justify.';
  if (set.bullet !== undefined && !['bullet', 'number', 'none'].includes(set.bullet)) return '"bullet" must be bullet, number or none.';
  if (set.lvl !== undefined && !(Number.isInteger(set.lvl) && set.lvl >= 0 && set.lvl <= 8)) return '"lvl" is a whole number from 0 to 8.';
  return Object.keys(set).length ? null : 'Nothing to change: give al, bullet or lvl.';
}
function patchPara(px, set) {
  const parts = paraParts(px), m = /^(<a:p(?:\s[^>]*)?>)(\s*(?:<a:pPr\b[^>]*?\/>|<a:pPr\b[\s\S]*?<\/a:pPr>))?/.exec(parts.head), pm = /^<a:pPr\b([^>]*?)(\/>|>([\s\S]*)<\/a:pPr>)$/.exec((m?.[2] || '').trim());
  let attrs = pm ? pm[1] : '', list = pm && pm[3] ? kids(pm[3]) : [];
  const put = (k, v) => { attrs = new RegExp(`\\s${k}="[^"]*"`).test(attrs) ? attrs.replace(new RegExp(`\\s${k}="[^"]*"`), v === null ? '' : ` ${k}="${v}"`) : v === null ? attrs : `${attrs} ${k}="${v}"`; };
  if (set.al) put('algn', { left: 'l', center: 'ctr', right: 'r', justify: 'just' }[set.al]);
  if (set.lvl !== undefined) put('lvl', set.lvl ? String(set.lvl) : null);
  if (set.bullet) {
    list = list.filter((k) => !BU.has(k.name));
    if (set.bullet === 'none') { put('marL', '0'); put('indent', '0'); list.push({ name: 'buNone', xml: '<a:buNone/>' }); }
    else { if (!/\smarL="[1-9]/.test(attrs)) { put('marL', '342900'); put('indent', '-342900'); } list.push(set.bullet === 'number' ? { name: 'buAutoNum', xml: '<a:buAutoNum type="arabicPeriod"/>' } : { name: 'buChar', xml: '<a:buChar char="&#8226;"/>' }); }
  }
  list.sort((x, y) => rank(PPR_ORDER, x.name) - rank(PPR_ORDER, y.name));
  const ppr = list.length ? `<a:pPr${attrs}>${list.map((k) => k.xml).join('')}</a:pPr>` : attrs.trim() ? `<a:pPr${attrs}/>` : '';
  return (m ? m[1] : parts.head) + ppr + parts.atoms.map((a) => a.xml).join('') + parts.tail;
}

/* ---------- shapes ---------- */

const idOf = (sx) => Number(attr(/<p:cNvPr\b([^>]*?)\/?>/.exec(sx)?.[1] || '', 'id'));
const nextId = (xml) => Math.max(1, ...[...xml.matchAll(/<p:cNvPr\b[^>]*?\sid="(\d+)"/g)].map((m) => Number(m[1]))) + 1;
const pt = (v) => Math.round(v * EMU);
const finite = (v, lo = -5000, hi = 5000) => Number.isFinite(v) && v >= lo && v <= hi;
const GEOMS = new Set(['rect', 'roundRect', 'ellipse', 'triangle', 'diamond', 'rightArrow', 'star5', 'line']);

function spprTokens(sx) { const m = /<p:spPr\b([^>]*?)(\/>|>([\s\S]*?)<\/p:spPr>)/.exec(sx); return m ? { m, list: kids(m[3] || '') } : null; }
const SP_ORDER = ['xfrm', 'custGeom', 'prstGeom', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'];
function writeSppr(sx, list) { const t = spprTokens(sx); list.sort((x, y) => rank(SP_ORDER, x.name) - rank(SP_ORDER, y.name)); return sx.slice(0, t.m.index) + `<p:spPr${t.m[1]}>${list.map((k) => k.xml).join('')}</p:spPr>` + sx.slice(t.m.index + t.m[0].length); }

/** A shape with another position, size or turn. Only what is given changes; a shape that takes its place from its layout gets all four from `box`. */
function placeShape(sx, tag, p, box) {
  const want = { x: p.x ?? box?.x, y: p.y ?? box?.y, w: p.w ?? box?.w, h: p.h ?? box?.h };
  if (tag === 'graphicFrame') {
    return sx.replace(/<p:xfrm\b([^>]*)>([\s\S]*?)<\/p:xfrm>/, (m, a, inner) => `<p:xfrm${a}><a:off x="${pt(want.x)}" y="${pt(want.y)}"/><a:ext cx="${pt(want.w)}" cy="${pt(want.h)}"/></p:xfrm>`);
  }
  const t = spprTokens(sx); if (!t) return null;
  const old = t.list.find((k) => k.name === 'xfrm'), oa = /<a:xfrm\b([^>]*)>/.exec(old?.xml || '')?.[1] || '';
  let attrs = oa; if (p.rot !== undefined) { attrs = attrs.replace(/\srot="[^"]*"/, ''); if (p.rot) attrs += ` rot="${Math.round(p.rot * 60000)}"`; }
  const list = t.list.filter((k) => k.name !== 'xfrm'); list.push({ name: 'xfrm', xml: `<a:xfrm${attrs}><a:off x="${pt(want.x)}" y="${pt(want.y)}"/><a:ext cx="${pt(want.w)}" cy="${pt(want.h)}"/></a:xfrm>` });
  return writeSppr(sx, list);
}

const rprOf = (o = {}) => { const at = `lang="en-US"${o.size ? ` sz="${Math.round(o.size * 100)}"` : ''}${o.bold !== undefined ? ` b="${o.bold ? 1 : 0}"` : ''} dirty="0"`; return o.color ? `<a:rPr ${at}><a:solidFill><a:srgbClr val="${o.color.slice(1).toLowerCase()}"/></a:solidFill></a:rPr>` : `<a:rPr ${at}/>`; };
const paraOf = (text, o) => `<a:p>${o?.al ? `<a:pPr algn="${{ left: 'l', center: 'ctr', right: 'r', justify: 'just' }[o.al]}"/>` : ''}${text ? newRuns(text, rprOf(o)) : ''}</a:p>`;
const textShape = (id, name, text, p) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${esc(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${pt(p.x)}" y="${pt(p.y)}"/><a:ext cx="${pt(p.w)}" cy="${pt(p.h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/>${text.split('\n').map((l) => paraOf(l, p)).join('')}</p:txBody></p:sp>`;
const planeShape = (id, name, geom, p) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${esc(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${pt(p.x)}" y="${pt(p.y)}"/><a:ext cx="${pt(p.w)}" cy="${pt(p.h)}"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${(p.fill || '#4472c4').slice(1).toLowerCase()}"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="${(p.line || '#2f528f').slice(1).toLowerCase()}"/></a:solidFill></a:ln></p:spPr><p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>`;
const pictureShape = (id, name, rid, alt, p) => `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${esc(name)}"${alt ? ` descr="${esc(alt)}"` : ''}/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${pt(p.x)}" y="${pt(p.y)}"/><a:ext cx="${pt(p.w)}" cy="${pt(p.h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;

/* ---------- the deck ---------- */

/** Edits to a deck: { buf (null when nothing changed), done: [...], notes: [sentences for what could not be done] }. */
/* ---------- table rows and columns ---------- */

const TR = /<a:tr\b[\s\S]*?<\/a:tr>/g, TC = /<a:tc\b[^>]*>[\s\S]*?<\/a:tc>/g, GC = /<a:gridCol\b[^>]*?(?:\/>|>[\s\S]*?<\/a:gridCol>)/g, LOOK = /<a:rPr\b[^>]*\/>|<a:rPr\b[^>]*>[\s\S]*?<\/a:rPr>/, PPR = /<a:pPr\b[^>]*\/>|<a:pPr\b[^>]*>[\s\S]*?<\/a:pPr>/;
const MAX_ROWS = 100, MAX_COLS = 30;
/** A table cell with its text replaced (or emptied), keeping its fill and borders and the look of its first paragraph and run. */
function blankCell(cell, text) {
  return cell.replace(/<a:txBody>[\s\S]*?<\/a:txBody>/, (tb) => {
    const p = /<a:p\b[^>]*>[\s\S]*?<\/a:p>/.exec(tb)?.[0] || '', pPr = PPR.exec(p)?.[0] || '', rPr = LOOK.exec(p)?.[0] || '', head = tb.slice(0, tb.indexOf('<a:p') >= 0 ? tb.indexOf('<a:p') : tb.indexOf('</a:txBody>'));
    const para = text ? `<a:p>${pPr}<a:r>${rPr}<a:t>${esc(text)}</a:t></a:r></a:p>` : `<a:p>${pPr}${rPr ? rPr.replace(/<a:rPr\b/, '<a:endParaRPr').replace(/<\/a:rPr>/, '</a:endParaRPr>') : ''}</a:p>`;
    return `${head}${para}</a:txBody>`;
  });
}
const widths = (grid) => grid.map((g) => Number(/\bw="(\d+)"/.exec(g)?.[1] || 0));
/** Add or remove a row or a column of a table's XML. Returns { sx, note } or { error }. A table with merged cells is left alone. */
function tableOp(sx, e) {
  const rows = sx.match(TR) || [], gridM = /<a:tblGrid>([\s\S]*?)<\/a:tblGrid>/.exec(sx), grid = gridM ? gridM[1].match(GC) || [] : [];
  if (!rows.length || !grid.length) return { error: 'The table has no rows or columns.' };
  if (/\b(?:gridSpan|rowSpan|hMerge|vMerge)="/.test(sx)) return { error: 'This table has merged cells, so rows and columns cannot be added or removed here.' };
  const nR = rows.length, nC = grid.length;
  const at = (v, max, dflt) => (v === undefined ? dflt : Number.isInteger(v) && v >= 0 && v <= max ? v : null);
  let outRows = rows, outGrid = grid, note;
  if (e.op === 'addrow') {
    const after = at(e.after, nR, nR); if (after === null) return { error: `"after" is a row number from 0 (at the top) to ${nR}.` };
    if (nR >= MAX_ROWS) return { error: `A table has at most ${MAX_ROWS} rows here.` };
    const texts = Array.isArray(e.text) ? e.text : []; if (texts.length > nC || texts.some((t) => typeof t !== 'string' || t.length > MAX_TEXT)) return { error: `"text" is a list of at most ${nC} strings, one for each column.` };
    const tpl = rows[Math.max(after, 1) - 1], row = tpl.replace(/<a:extLst>[\s\S]*?<\/a:extLst>/g, ''); let k = 0;
    const made = row.replace(TC, (c) => blankCell(c, texts[k++] || ''));
    outRows = [...rows.slice(0, after), made, ...rows.slice(after)]; note = `added a row after row ${after}`;
  } else if (e.op === 'deleterow') {
    if (!Number.isInteger(e.row) || e.row < 1 || e.row > nR) return { error: `"row" is a row number from 1 to ${nR}.` };
    if (nR === 1) return { error: 'A table keeps at least one row.' };
    outRows = rows.filter((_, i) => i !== e.row - 1); note = `deleted row ${e.row}`;
  } else if (e.op === 'addcol') {
    const after = at(e.after, nC, nC); if (after === null) return { error: `"after" is a column number from 0 (at the left) to ${nC}.` };
    if (nC >= MAX_COLS) return { error: `A table has at most ${MAX_COLS} columns here.` };
    const texts = Array.isArray(e.text) ? e.text : []; if (texts.length > nR || texts.some((t) => typeof t !== 'string' || t.length > MAX_TEXT)) return { error: `"text" is a list of at most ${nR} strings, one for each row.` };
    const w = widths(grid), total = w.reduce((a, b) => a + b, 0), neu = Math.round(total / (nC + 1)), keep = (total - neu) / total, ws = w.map((x) => Math.round(x * keep)); ws[ws.length - 1] += total - neu - ws.reduce((a, b) => a + b, 0);
    const gc = (g, wv) => g.replace(/\bw="\d+"/, `w="${wv}"`);
    const tplG = grid[Math.max(after, 1) - 1].replace(/<a:extLst>[\s\S]*?<\/a:extLst>/g, '');
    outGrid = [...grid.map((g, i) => gc(g, ws[i])).slice(0, after), gc(tplG, neu), ...grid.map((g, i) => gc(g, ws[i])).slice(after)];
    outRows = rows.map((r, ri) => { const cells = r.match(TC) || []; if (cells.length !== nC) return r; const made = blankCell(cells[Math.max(after, 1) - 1], texts[ri] || ''); let k = 0; return r.replace(TC, (c) => { k++; return (after === 0 && k === 1 ? made : '') + c + (after > 0 && k === after ? made : ''); }); });
    note = `added a column after column ${after}`;
  } else {
    if (!Number.isInteger(e.col) || e.col < 1 || e.col > nC) return { error: `"col" is a column number from 1 to ${nC}.` };
    if (nC === 1) return { error: 'A table keeps at least one column.' };
    const w = widths(grid), total = w.reduce((a, b) => a + b, 0), left = total - w[e.col - 1], ws = w.map((x) => Math.round((x * total) / left)); 
    const keepIdx = grid.map((_, i) => i).filter((i) => i !== e.col - 1), sized = keepIdx.map((i) => ws[i]); sized[sized.length - 1] += total - sized.reduce((a, b) => a + b, 0);
    outGrid = keepIdx.map((i, j) => grid[i].replace(/\bw="\d+"/, `w="${sized[j]}"`));
    outRows = rows.map((r) => { let k = 0; return r.replace(TC, (c) => (++k === e.col ? '' : c)); }); note = `deleted column ${e.col}`;
  }
  let out = sx.replace(TR, () => '\u0000').replace(/(?:\u0000)+/, () => outRows.join('')).replace(/\u0000/g, '');
  out = out.replace(/<a:tblGrid>[\s\S]*?<\/a:tblGrid>/, () => `<a:tblGrid>${outGrid.join('')}</a:tblGrid>`);
  const height = outRows.reduce((a, r) => a + Number(/<a:tr\b[^>]*\bh="(\d+)"/.exec(r)?.[1] || 0), 0);
  if (height) out = out.replace(/(<p:xfrm>[\s\S]*?<a:ext cx="\d+" cy=")\d+(")/, `$1${height}$2`);
  return { sx: out, note };
}

export function edit(buf, edits) {
  const pkg = open(buf), done = [], notes = [], parts = new Map(), removed = new Set(), added = [];
  const base = model(buf), orig = slideList(pkg), order = orig.map((s) => ({ ...s })), size = slideSize(pkg), dead = new Set();
  const get = (n) => (removed.has(n) ? '' : parts.has(n) ? parts.get(n) : pkg.xml(n)), set = (n, v) => { if (!pkg.all[n] && !parts.has(n)) added.push(n); parts.set(n, v); };
  const bin = new Map(); // new binary parts (pictures)
  const exists = (n) => !removed.has(n) && (parts.has(n) || bin.has(n) || !!pkg.all[n]);
  const ctx = {
    override(part, type) { const x = get('[Content_Types].xml'); if (!new RegExp(`PartName="/${rx(part)}"`).test(x)) set('[Content_Types].xml', x.replace('</Types>', `<Override PartName="/${part}" ContentType="${type}"/></Types>`)); },
    unoverride(part) { set('[Content_Types].xml', get('[Content_Types].xml').replace(new RegExp(`<Override\\s+PartName="/${rx(part)}"[^>]*?/>`), '')); },
    ext(e, mime) { const x = get('[Content_Types].xml'); if (!new RegExp(`<Default\\s+Extension="${e}"`, 'i').test(x)) set('[Content_Types].xml', x.replace(/(<Types\b[^>]*>)/, `$1<Default Extension="${e}" ContentType="${mime}"/>`)); },
    rel(owner, type, target, external = false) { const rn = relsName(owner), x = get(rn) || `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`, id = `rId${Math.max(0, ...[...x.matchAll(/Id="rId(\d+)"/g)].map((m) => Number(m[1]))) + 1}`; set(rn, x.replace('</Relationships>', `<Relationship Id="${id}" Type="${T}/${type}" Target="${external ? esc(target) : target}"${external ? ' TargetMode="External"' : ''}/></Relationships>`)); return id; },
    unrel(owner, id) { const rn = relsName(owner); set(rn, get(rn).replace(new RegExp(`<Relationship\\s[^>]*?Id="${id}"[^>]*?/>`), '')); },
  };
  const slideAt = (e, key = 'slide') => {
    const n = e[key];
    if (!Number.isInteger(n) || n < 1 || n > orig.length) { notes.push(`There is no slide ${JSON.stringify(n)} (the deck has slides 1 to ${orig.length}).`); return null; }
    if (dead.has(n)) { notes.push(`Slide ${n} is deleted by an earlier edit.`); return null; }
    return { n, part: orig[n - 1].part };
  };
  const shapeAt = (e, sl) => {
    const x = get(sl.part), id = e.shape;
    if (!Number.isInteger(id)) { notes.push('Give "shape": the id of a shape on that slide, from slides_read.'); return null; }
    for (const s of shapeSlices(x)) if (idOf(x.slice(s.start, s.end)) === id) return { x, tag: s.tag, start: s.start, end: s.end, sx: x.slice(s.start, s.end), id };
    notes.push(`Slide ${sl.n} has no shape with id ${id}. Its shapes: ${shapeSlices(x).map((s) => idOf(x.slice(s.start, s.end))).join(', ') || 'none'}.`); return null;
  };
  const putShape = (sl, f, sx) => set(sl.part, f.x.slice(0, f.start) + sx + f.x.slice(f.end));
  const cap = (t, what) => { if (typeof t !== 'string') { notes.push(`${what} needs text.`); return false; } if (t.length > MAX_TEXT) { notes.push(`${what} is at most ${MAX_TEXT} characters.`); return false; } return true; };
  const textBox = (sx, tag) => (tag === 'sp' ? /<p:txBody>([\s\S]*?)<\/p:txBody>/.exec(sx) : null);
  const bump = (sl, desc) => done.push(`${desc} on slide ${sl.n}`);
  const list = Array.isArray(edits) ? edits : [];
  const newPart = (dir, base2, ext2) => { let n = 1; const re = new RegExp(`^${rx(dir)}${rx(base2)}(\\d+)\\.${ext2}$`); const all = [...Object.keys(pkg.all), ...added, ...bin.keys()]; for (const a of all) { const m = re.exec(a); if (m) n = Math.max(n, Number(m[1]) + 1); } return `${dir}${base2}${n}.${ext2}`; };

  for (let e of list) {
    if (!e || typeof e !== 'object' || typeof e.op !== 'string') { notes.push('Each edit needs an "op".'); continue; }
    try {
      if (e.op === 'align') { // lining a shape up on the slide is a move to the right place
        const sl0 = slideAt(e); if (!sl0) continue;
        if (!['left', 'center', 'right', undefined].includes(e.horizontal) || !['top', 'middle', 'bottom', undefined].includes(e.vertical) || (e.horizontal === undefined && e.vertical === undefined)) { notes.push('"align" needs horizontal (left, center or right) and/or vertical (top, middle or bottom).'); continue; }
        if (!shapeAt(e, sl0)) continue;
        const b0 = base.slides[sl0.n - 1]?.shapes.find((s) => s.id === e.shape);
        if (!b0 || b0.x === undefined) { notes.push(`Shape ${JSON.stringify(e.shape)} on slide ${sl0.n} has no position of its own to line up (it takes its place from its layout): move it first.`); continue; }
        e = { op: 'move', slide: e.slide, shape: e.shape, ...alignOn(b0, size, e.horizontal, e.vertical) };
      }
      if (e.op === 'set') {
        const sl = slideAt(e); if (!sl) continue; const f = shapeAt(e, sl); if (!f) continue; if (!cap(e.text, 'A text change')) continue;
        if (f.tag === 'grpSp' || f.tag === 'pic' || (f.tag === 'graphicFrame')) { notes.push(`Shape ${f.id} on slide ${sl.n} is ${f.tag === 'graphicFrame' ? 'a table or object (use "cell" for a table cell)' : f.tag === 'pic' ? 'a picture' : 'a group'}, which has no text of its own to set.`); continue; }
        let sx = f.sx; const tb = textBox(sx, f.tag);
        if (tb) sx = sx.replace(tb[0], `<p:txBody>${setBodyText(tb[1], e.text)}</p:txBody>`);
        else sx = sx.replace(/<\/p:sp>$/, `<p:txBody><a:bodyPr/><a:lstStyle/>${e.text.split('\n').map((l) => paraOf(l)).join('')}</p:txBody></p:sp>`);
        if (sx === f.sx) continue; putShape(sl, f, sx); bump(sl, `text of shape ${f.id}`);
      } else if (e.op === 'replace') {
        if (typeof e.find !== 'string' || !e.find) { notes.push('A replace needs "find".'); continue; } if (typeof e.replace !== 'string') { notes.push('A replace needs "replace" (it can be "").'); continue; }
        const re = new RegExp(rx(e.find), e.matchCase ? 'g' : 'gi'), targets = e.slide !== undefined ? [slideAt(e)].filter(Boolean) : orig.map((s, i) => ({ n: i + 1, part: s.part })).filter((s) => !dead.has(s.n));
        if (e.slide !== undefined && !targets.length) continue; let count = 0;
        for (const sl of targets) {
          const x = get(sl.part); let out = '', at = 0;
          for (const s of shapeSlices(x)) {
            if (!['sp', 'graphicFrame'].includes(s.tag)) continue; const sx = x.slice(s.start, s.end); if (e.shape !== undefined && idOf(sx) !== e.shape) continue;
            const nx = mapParas(sx, (px) => { const t = paraText(px); if (!re.test(t)) { re.lastIndex = 0; return px; } re.lastIndex = 0; count += (t.match(re) || []).length; re.lastIndex = 0; return setParaText(px, t.replace(re, () => e.replace)); });
            if (nx !== sx) { out += x.slice(at, s.start) + nx; at = s.end; }
          }
          if (at) set(sl.part, out + x.slice(at));
        }
        if (count) done.push(`replaced ${JSON.stringify(e.find)} ${count} time${count === 1 ? '' : 's'}`); else notes.push(`${JSON.stringify(e.find)} was not found.`);
      } else if (e.op === 'cell') {
        const sl = slideAt(e); if (!sl) continue; const f = shapeAt(e, sl); if (!f) continue; if (!cap(e.text, 'A cell change')) continue;
        if (f.tag !== 'graphicFrame' || !/<a:tbl>/.test(f.sx)) { notes.push(`Shape ${f.id} on slide ${sl.n} is not a table.`); continue; }
        let r = 0, changed = false, found = false;
        const sx = f.sx.replace(/<a:tr\b[\s\S]*?<\/a:tr>/g, (row) => { r++; if (r !== e.row) return row; let c = 0; return row.replace(/<a:tc\b[^>]*>[\s\S]*?<\/a:tc>/g, (cell) => { c++; if (c !== e.col) return cell; found = true; return cell.replace(/(<a:txBody>)([\s\S]*?)(<\/a:txBody>)/, (m, a, inner, z) => { const nx = setBodyText(inner, e.text); changed ||= nx !== inner; return a + nx + z; }); }); });
        if (!found) { notes.push(`Table ${f.id} on slide ${sl.n} has no row ${e.row}, column ${e.col}.`); continue; }
        if (changed) { putShape(sl, f, sx); bump(sl, `cell ${e.row},${e.col} of table ${f.id}`); }
      } else if (e.op === 'addrow' || e.op === 'deleterow' || e.op === 'addcol' || e.op === 'deletecol') {
        const sl = slideAt(e); if (!sl) continue; const f = shapeAt(e, sl); if (!f) continue;
        if (f.tag !== 'graphicFrame' || !/<a:tbl>/.test(f.sx)) { notes.push(`Shape ${f.id} on slide ${sl.n} is not a table.`); continue; }
        const t = tableOp(f.sx, e); if (t.error) { notes.push(`Table ${f.id} on slide ${sl.n}: ${t.error}`); continue; }
        putShape(sl, f, t.sx); bump(sl, `${t.note} of table ${f.id}`);
      } else if (e.op === 'format') {
        const sl = slideAt(e); if (!sl) continue; const f = shapeAt(e, sl); if (!f) continue; const ch = checkRun(e.set); if (typeof ch === 'string') { notes.push(ch); continue; }
        if (!['sp', 'graphicFrame'].includes(f.tag)) { notes.push(`Shape ${f.id} on slide ${sl.n} has no text to format.`); continue; }
        let k = 0; const only = Number.isInteger(e.paragraph) ? e.paragraph : null;
        const sx = mapParas(f.sx, (px) => { k++; if (only !== null && k !== only) return px; const t = paraText(px); if (Number.isInteger(e.from) && Number.isInteger(e.to) && only !== null) { return e.to > e.from && e.from >= 0 && e.to <= t.length ? formatRange(px, e.from, e.to, ch) : px; } if (typeof e.find === 'string' && e.find) { const re = new RegExp(rx(e.find), e.matchCase ? 'g' : 'gi'); let out = px, shift = 0; for (const m of t.matchAll(re)) { out = formatRange(out, m.index, m.index + m[0].length, ch); shift++; } return out; } return t ? formatRange(px, 0, t.length, ch) : px; });
        if (sx === f.sx) { notes.push(typeof e.find === 'string' && e.find ? `${JSON.stringify(e.find)} is not in shape ${f.id} on slide ${sl.n}.` : `Shape ${f.id} on slide ${sl.n} has no text to format.`); continue; }
        putShape(sl, f, sx); bump(sl, `formatted shape ${f.id}`);
      } else if (e.op === 'paragraph') {
        const sl = slideAt(e); if (!sl) continue; const f = shapeAt(e, sl); if (!f) continue; const bad = checkPara(e.set); if (bad) { notes.push(bad); continue; }
        if (!['sp', 'graphicFrame'].includes(f.tag)) { notes.push(`Shape ${f.id} on slide ${sl.n} has no paragraphs.`); continue; }
        let k = 0; const only = Number.isInteger(e.paragraph) ? e.paragraph : null;
        const sx = mapParas(f.sx, (px) => { k++; return only !== null && k !== only ? px : patchPara(px, e.set); });
        if (sx !== f.sx) { putShape(sl, f, sx); bump(sl, `paragraphs of shape ${f.id}`); }
      } else if (e.op === 'move') {
        const sl = slideAt(e); if (!sl) continue; const f = shapeAt(e, sl); if (!f) continue;
        const badK = ['x', 'y', 'w', 'h'].find((k) => e[k] !== undefined && !finite(e[k], k === 'w' || k === 'h' ? 0.5 : -5000)); if (badK) { notes.push(`"${badK}" is a number of points${badK === 'w' || badK === 'h' ? ' above 0' : ''}.`); continue; }
        if (f.tag === 'grpSp') { notes.push(`Shape ${f.id} on slide ${sl.n} is a group, which cannot be moved here.`); continue; }
        if (e.rot !== undefined && !finite(e.rot, -360, 360)) { notes.push('"rot" is degrees, -360 to 360.'); continue; }
        const b = base.slides[sl.n - 1]?.shapes.find((s) => s.id === f.id), box = b && b.x !== undefined ? { x: b.x, y: b.y, w: b.w, h: b.h } : null;
        const w = e.w ?? box?.w, h = e.h ?? box?.h, x = e.x ?? box?.x, y = e.y ?? box?.y;
        if (![x, y, w, h].every((v) => v !== undefined)) { notes.push(`Shape ${f.id} on slide ${sl.n} takes its place from its layout: give x, y, w and h together.`); continue; }
        const sx = placeShape(f.sx, f.tag, { x, y, w, h, rot: e.rot }, box); if (sx === null) { notes.push(`Shape ${f.id} cannot be moved.`); continue; }
        putShape(sl, f, sx); bump(sl, `moved shape ${f.id}`);
      } else if (e.op === 'style') {
        const sl = slideAt(e); if (!sl) continue; const f = shapeAt(e, sl); if (!f) continue;
        if (!['sp', 'cxnSp'].includes(f.tag)) { notes.push(`Shape ${f.id} on slide ${sl.n} has no fill or outline.`); continue; }
        const badC = ['fill', 'line'].find((k) => e[k] !== undefined && e[k] !== 'none' && !HEX.test(e[k])); if (badC) { notes.push(`"${badC}" is a colour like "#cc0000", or "none".`); continue; }
        if (e.lineWidth !== undefined && !finite(e.lineWidth, 0, 100)) { notes.push('"lineWidth" is points, 0 to 100.'); continue; }
        if (e.fill === undefined && e.line === undefined && e.lineWidth === undefined) { notes.push('A style change needs fill, line or lineWidth.'); continue; }
        const t = spprTokens(f.sx); if (!t) { notes.push(`Shape ${f.id} cannot be styled.`); continue; }
        let l = t.list;
        if (e.fill !== undefined) l = [...l.filter((k) => !FILL.has(k.name)), e.fill === 'none' ? { name: 'noFill', xml: '<a:noFill/>' } : { name: 'solidFill', xml: `<a:solidFill><a:srgbClr val="${e.fill.slice(1).toLowerCase()}"/></a:solidFill>` }];
        if (e.line !== undefined || e.lineWidth !== undefined) {
          const old = l.find((k) => k.name === 'ln'), w = e.lineWidth !== undefined ? Math.round(e.lineWidth * EMU) : Number(attr(/<a:ln\b([^>]*)/.exec(old?.xml || '')?.[1] || '', 'w')) || 12700;
          const fillx = e.line === 'none' ? '<a:noFill/>' : e.line ? `<a:solidFill><a:srgbClr val="${e.line.slice(1).toLowerCase()}"/></a:solidFill>` : /<a:(?:noFill\s*\/>|solidFill>[\s\S]*?<\/a:solidFill>)/.exec(old?.xml || '')?.[0] || '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>';
          const rest = (old ? /^<a:ln\b[^>]*?>([\s\S]*)<\/a:ln>$/.exec(old.xml)?.[1] || '' : '').replace(/<a:(?:noFill\s*\/>|solidFill>[\s\S]*?<\/a:solidFill>)/, '');
          l = [...l.filter((k) => k.name !== 'ln'), { name: 'ln', xml: `<a:ln w="${w}">${fillx}${rest}</a:ln>` }];
        }
        putShape(sl, f, writeSppr(f.sx, l)); bump(sl, `style of shape ${f.id}`);
      } else if (e.op === 'background') {
        const sl = slideAt(e); if (!sl) continue;
        if (e.fill !== null && e.fill !== 'none' && !HEX.test(String(e.fill))) { notes.push('"fill" is a colour like "#1c033c", or "none" to follow the layout.'); continue; }
        set(sl.part, setBackground(get(sl.part), e.fill === null || e.fill === 'none' ? null : e.fill)); bump(sl, e.fill === null || e.fill === 'none' ? 'background back to the layout\'s' : 'background colour');
      } else if (e.op === 'order') {
        const sl = slideAt(e); if (!sl) continue; const f = shapeAt(e, sl); if (!f) continue;
        if (!['front', 'back', 'forward', 'backward'].includes(e.to)) { notes.push('"to" must be front, back, forward or backward.'); continue; }
        const sls = shapeSlices(f.x), i = sls.findIndex((s) => s.start === f.start);
        const next = i < 0 ? null : reorder(f.x, sls, i, e.to); if (next === null) { notes.push(`Shape ${f.id} on slide ${sl.n} is already ${e.to === 'front' || e.to === 'forward' ? 'in front' : 'at the back'}.`); continue; }
        set(sl.part, next); bump(sl, `shape ${f.id} sent to the ${e.to}`);
      } else if (e.op === 'link') {
        const sl = slideAt(e); if (!sl) continue; const f = shapeAt(e, sl); if (!f) continue;
        const off = e.url === '' || e.url === null;
        if (!off && !isUrl(e.url)) { notes.push('A link must start with http://, https:// or mailto:, or be "" to take it away.'); continue; }
        if (e.paragraph !== undefined && !(Number.isInteger(e.paragraph) && e.paragraph >= 1)) { notes.push('"paragraph" counts from 1.'); continue; }
        const rid = off ? null : ctx.rel(sl.part, 'hyperlink', e.url.trim(), true);
        if (e.paragraph !== undefined) { const r = linkText(f.sx, rid, e.paragraph); if (!r.runs) { notes.push(`Shape ${f.id} on slide ${sl.n} has no text${e.paragraph ? ` in paragraph ${e.paragraph}` : ''} to link.`); continue; } putShape(sl, f, r.sx); bump(sl, `${off ? 'link removed from' : 'link on'} the text of shape ${f.id}`); }
        else { putShape(sl, f, linkShape(f.sx, rid)); bump(sl, `${off ? 'link removed from' : 'link on'} shape ${f.id}`); }
      } else if (e.op === 'deleteshape') {
        const sl = slideAt(e); if (!sl) continue; const f = shapeAt(e, sl); if (!f) continue;
        set(sl.part, f.x.slice(0, f.start) + f.x.slice(f.end)); bump(sl, `deleted shape ${f.id}`);
      } else if (e.op === 'addtext' || e.op === 'addshape' || e.op === 'addpicture') {
        const sl = slideAt(e); if (!sl) continue; const x = get(sl.part); if (!x.includes('</p:spTree>')) { notes.push(`Slide ${sl.n} cannot take new shapes.`); continue; }
        const dflt = e.op === 'addtext' ? { x: 50, y: 50, w: 300, h: 40 } : e.op === 'addshape' ? { x: 100, y: 100, w: 200, h: 120 } : { x: 100, y: 100, w: 240, h: 160 };
        const p = { ...dflt, x: e.x ?? dflt.x, y: e.y ?? dflt.y, w: e.w ?? dflt.w, h: e.h ?? dflt.h };
        const badP = ['x', 'y', 'w', 'h'].find((k) => !finite(p[k], k === 'w' || k === 'h' ? 0.5 : -5000, 5000));
        if (badP) { notes.push(`"${badP}" is a number of points.`); continue; } const id = nextId(x); let xml;
        if (e.op === 'addtext') {
          if (!cap(e.text, 'A text box')) continue; if (e.size !== undefined && !finite(e.size, 1, 400)) { notes.push('"size" is points, 1 to 400.'); continue; } if (e.color !== undefined && !HEX.test(e.color)) { notes.push('"color" is like "#cc0000".'); continue; }
          if (e.al !== undefined && !['left', 'center', 'right', 'justify'].includes(e.al)) { notes.push('"al" must be left, center, right or justify.'); continue; }
          xml = textShape(id, `TextBox ${id}`, e.text, { ...p, size: e.size, bold: e.bold, color: e.color, al: e.al });
        } else if (e.op === 'addshape') {
          if (!GEOMS.has(e.geom || 'rect')) { notes.push(`Unknown shape ${JSON.stringify(e.geom)}: use ${[...GEOMS].join(', ')}.`); continue; } const badS = ['fill', 'line'].find((k) => e[k] !== undefined && !HEX.test(e[k])); if (badS) { notes.push(`"${badS}" is a colour like "#cc0000".`); continue; }
          xml = planeShape(id, `Shape ${id}`, e.geom || 'rect', { ...p, fill: e.fill, line: e.line });
        } else {
          const b = Buffer.isBuffer(e.bytes) ? e.bytes : null, info = b && sniff(b); if (!info) { notes.push('A picture must be a PNG, JPEG or GIF file.'); continue; } if (b.length > MAX_PICTURE) { notes.push('A picture is at most 8 MB.'); continue; }
          if (e.w === undefined && e.h === undefined) { const k = Math.min(1, (size.w * 0.6) / (info.w * 0.75), (size.h * 0.6) / (info.h * 0.75)); p.w = Math.round(info.w * 0.75 * k * 10) / 10; p.h = Math.round(info.h * 0.75 * k * 10) / 10; }
          else if (e.w === undefined) p.w = Math.round(p.h * info.w / info.h * 10) / 10; else if (e.h === undefined) p.h = Math.round(p.w * info.h / info.w * 10) / 10;
          const name = newPart('ppt/media/', 'image', info.ext); bin.set(name, b); ctx.ext(info.ext, MIME[info.ext]); const rid = ctx.rel(sl.part, 'image', `../media/${name.replace(/^.*\//, '')}`);
          xml = pictureShape(id, `Picture ${id}`, rid, typeof e.alt === 'string' ? e.alt.slice(0, 500) : '', p);
        }
        set(sl.part, x.replace('</p:spTree>', `${xml}</p:spTree>`)); done.push(`added ${e.op === 'addtext' ? 'a text box' : e.op === 'addshape' ? 'a shape' : 'a picture'} (id ${id}) to slide ${sl.n}`);
      } else if (e.op === 'notes') {
        const sl = slideAt(e); if (!sl) continue; if (!cap(e.text, 'Notes')) continue;
        const rel = Object.values(relsOf({ ...pkg, xml: get, all: pkg.all }, sl.part)).find((r) => r.type === 'notesSlide');
        if (rel) {
          const x = get(rel.target); let changed = false;
          const nx = (() => { for (const s of shapeSlices(x)) { const sx = x.slice(s.start, s.end), ph = placeholder(sx); if (ph?.type === 'body') { const tb = textBox(sx, s.tag); if (tb) { const out = sx.replace(tb[0], `<p:txBody>${setBodyText(tb[1], e.text)}</p:txBody>`); changed = out !== sx; return x.slice(0, s.start) + out + x.slice(s.end); } } } return null; })();
          if (nx === null) { notes.push(`The notes page of slide ${sl.n} has no text area.`); continue; } if (changed) { set(rel.target, nx); bump(sl, 'speaker notes'); } continue;
        }
        const master = Object.values(relsOf({ ...pkg, xml: get, all: pkg.all }, PRES)).find((r) => r.type === 'notesMaster')?.target;
        if (!master) { notes.push('This deck has no notes master, so speaker notes cannot be added here: add notes in PowerPoint once and they can be edited.'); continue; }
        const name = newPart('ppt/notesSlides/', 'notesSlide', 'xml');
        set(name, `${HEAD}<p:notes ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${e.text.split('\n').map((l) => `<a:p>${l ? `<a:r><a:rPr lang="en-US"/><a:t>${esc(l)}</a:t></a:r>` : ''}</a:p>`).join('')}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`);
        ctx.override(name, CT.notes); ctx.rel(name, 'notesMaster', `../notesMasters/${master.replace(/^.*\//, '')}`); ctx.rel(name, 'slide', `../slides/${sl.part.replace(/^.*\//, '')}`); ctx.rel(sl.part, 'notesSlide', `../notesSlides/${name.replace(/^.*\//, '')}`);
        bump(sl, 'speaker notes');
      } else if (e.op === 'addslide' || e.op === 'duplicate') {
        const pos = e.op === 'duplicate' ? (() => { const sl = slideAt(e); return sl ? order.findIndex((o) => o.part === sl.part) + 1 : -1; })() : e.after === undefined ? order.length : Number.isInteger(e.after) && e.after >= 0 && e.after <= orig.length ? (e.after === 0 ? 0 : order.findIndex((o) => o.part === orig[e.after - 1].part) + 1) : -1;
        if (pos < 0) { if (e.op === 'addslide') notes.push(`"after" is a slide number from 0 to ${orig.length}.`); continue; }
        if (order.length >= 500) { notes.push('A deck can have at most 500 slides here.'); continue; }
        const name = newPart('ppt/slides/', 'slide', 'xml'); let xml, relsXml;
        if (e.op === 'duplicate') {
          const src = orig[e.slide - 1].part; xml = get(src); relsXml = get(relsName(src)).replace(/<Relationship\s[^>]*?Type="[^"]*\/notesSlide"[^>]*?\/>/g, '');
        } else {
          const layouts = layoutList({ ...pkg, xml: get, all: pkg.all }); if (!layouts.length) { notes.push('This deck has no layouts to make a slide from.'); continue; }
          const want = e.layout === undefined ? (layouts.find((l) => /title and content/i.test(l.name)) || layouts[0]) : Number.isInteger(e.layout) ? layouts[e.layout - 1] : layouts.find((l) => l.name.toLowerCase() === String(e.layout).toLowerCase());
          if (!want) { notes.push(`Unknown layout ${JSON.stringify(e.layout)}. The layouts are: ${layouts.map((l, i) => `${i + 1} ${l.name}`).join(', ')}.`); continue; }
          if ((e.title !== undefined && !cap(e.title, 'A title')) || (e.body !== undefined && !cap(e.body, 'A body'))) continue;
          const lx = get(want.part); let id = 1; const sps = [];
          for (const s of shapeSlices(lx)) {
            const sx = lx.slice(s.start, s.end), ph = placeholder(sx); if (!ph || ['dt', 'ftr', 'sldNum', 'hdr', 'sldImg'].includes(ph.type)) continue;
            const tag = /<p:ph\b[^>]*?\/>/.exec(sx)?.[0] || '<p:ph/>', isTitle = /^(title|ctrTitle)$/.test(ph.type), text = isTitle ? e.title : sps.some((q) => !q.title && q.filled) ? undefined : e.body;
            const r = { title: isTitle, filled: false }; let body = '<a:p><a:endParaRPr lang="en-US"/></a:p>';
            if (typeof text === 'string' && text) { body = text.split('\n').map((l) => `<a:p>${l ? `<a:r><a:rPr lang="en-US"/><a:t>${esc(l)}</a:t></a:r>` : ''}</a:p>`).join(''); r.filled = true; }
            id++; sps.push({ ...r, xml: `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${esc(/<p:cNvPr\b[^>]*?\sname="([^"]*)"/.exec(sx)?.[1] || `Placeholder ${id}`)}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${tag}</p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${body}</p:txBody></p:sp>` });
          }
          xml = `${HEAD}<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${sps.map((q) => q.xml).join('')}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
          relsXml = `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${T}/slideLayout" Target="../slideLayouts/${want.part.replace(/^.*\//, '')}"/></Relationships>`;
        }
        set(name, xml); set(relsName(name), relsXml); ctx.override(name, CT.slide);
        const rid = ctx.rel(PRES, 'slide', `slides/${name.replace(/^.*\//, '')}`), sid = Math.max(255, ...order.map((o) => o.id || 0)) + 1;
        order.splice(pos, 0, { id: sid, rid, part: name }); done.push(`${e.op === 'duplicate' ? `duplicated slide ${e.slide}` : 'added a slide'} (it is slide ${pos + 1} now)`);
      } else if (e.op === 'deleteslide') {
        const sl = slideAt(e); if (!sl) continue;
        if (order.length <= 1) { notes.push('A deck keeps at least one slide.'); continue; }
        const i = order.findIndex((o) => o.part === sl.part), entry = order[i]; order.splice(i, 1); dead.add(sl.n);
        const notesPart = Object.values(relsOf({ ...pkg, xml: get, all: pkg.all }, sl.part)).find((r) => r.type === 'notesSlide')?.target;
        for (const part of [sl.part, relsName(sl.part), ...(notesPart ? [notesPart, relsName(notesPart)] : [])]) removed.add(part);
        ctx.unoverride(sl.part); if (notesPart) ctx.unoverride(notesPart); ctx.unrel(PRES, entry.rid); done.push(`deleted slide ${sl.n}`);
      } else if (e.op === 'moveslide') {
        const sl = slideAt(e); if (!sl) continue; if (!Number.isInteger(e.to) || e.to < 1 || e.to > order.length) { notes.push(`"to" is a position from 1 to ${order.length}.`); continue; }
        const i = order.findIndex((o) => o.part === sl.part), [it] = order.splice(i, 1); order.splice(e.to - 1, 0, it); if (i !== e.to - 1) done.push(`moved slide ${sl.n} to position ${e.to}`);
      } else notes.push(`Unknown op ${JSON.stringify(e.op)}: use set, replace, cell, addrow, deleterow, addcol, deletecol, format, paragraph, style, move, align, order, link, background, addtext, addshape, addpicture, deleteshape, addslide, duplicate, deleteslide, moveslide or notes.`);
    } catch (err) { notes.push(`An edit (${e.op}) could not be applied: ${err.message}`); }
  }

  const orderNow = order.map((o) => o.part).join('|'), before = orig.map((o) => o.part).join('|');
  if (orderNow !== before || added.some((a) => /^ppt\/slides\/slide\d+\.xml$/.test(a))) {
    const pres = get(PRES), listXml = `<p:sldIdLst>${order.map((o) => `<p:sldId id="${o.id}" r:id="${o.rid}"/>`).join('')}</p:sldIdLst>`;
    set(PRES, /<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/.test(pres) ? pres.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, listXml) : pres);
  }
  const changed = [...parts.keys()].some((k) => !pkg.all[k] || parts.get(k) !== pkg.xml(k)) || removed.size > 0 || bin.size > 0;
  if (!changed) return { buf: null, done, notes };
  const names = [...pkg.names.filter((n) => !removed.has(n)), ...added.filter((n) => !pkg.all[n] && !removed.has(n)), ...[...bin.keys()]];
  return { buf: zip([...new Set(names)].map((n) => ({ name: n, data: bin.get(n) ?? (parts.has(n) ? Buffer.from(parts.get(n), 'utf8') : pkg.all[n]) }))), done, notes };
}

/* ---------- what changed between two versions of a deck ---------- */

/** What differs between two models, for the list of the Copilot's changes: slides added, removed, moved; shapes added, removed, changed; notes. */
export function diff(a, b, limit = 120) {
  const out = []; const push = (c) => { if (out.length < limit) out.push(c); else out.more = (out.more || 0) + 1; };
  const aIds = new Map(a.slides.map((s) => [s.id, s])), bIds = new Map(b.slides.map((s) => [s.id, s]));
  for (const s of a.slides) if (!bIds.has(s.id)) push({ kind: 'removed', slide: s.n, what: 'slide', before: titleOf(s) });
  for (const s of b.slides) {
    const o = aIds.get(s.id);
    if (!o) { push({ kind: 'added', slide: s.n, what: 'slide', after: titleOf(s) }); continue; }
    if (o.n !== s.n) push({ kind: 'moved', slide: s.n, what: 'slide', before: `slide ${o.n}`, after: `slide ${s.n}` });
    const ob = new Map(o.shapes.map((x) => [x.id, x]));
    for (const x of s.shapes) {
      const y = ob.get(x.id);
      if (!y) { push({ kind: 'added', slide: s.n, shape: x.id, what: x.kind, name: x.name, after: x.text || x.alt || '' }); continue; }
      const same = JSON.stringify([x.text, x.paras?.map((p) => [p.runs.map((r) => r.f), p.al, p.bu, p.lvl]), x.table?.rows, x.fill, x.line]);
      if (x.text !== y.text) push({ kind: 'changed', slide: s.n, shape: x.id, what: x.kind, name: x.name, before: y.text || '', after: x.text || '' });
      else if (same !== JSON.stringify([y.text, y.paras?.map((p) => [p.runs.map((r) => r.f), p.al, p.bu, p.lvl]), y.table?.rows, y.fill, y.line])) push({ kind: 'changed', slide: s.n, shape: x.id, what: x.kind, name: x.name, before: y.text || '', after: x.text || '', look: true });
      else if ([x.x, x.y, x.w, x.h].join() !== [y.x, y.y, y.w, y.h].join()) push({ kind: 'moved', slide: s.n, shape: x.id, what: x.kind, name: x.name });
    }
    for (const y of o.shapes) if (!s.shapes.some((x) => x.id === y.id)) push({ kind: 'removed', slide: s.n, shape: y.id, what: y.kind, name: y.name, before: y.text || '' });
    if (o.notes !== s.notes) push({ kind: 'changed', slide: s.n, what: 'notes', before: o.notes, after: s.notes });
  }
  return out;
}
const titleOf = (s) => s.shapes.find((x) => /title/i.test(x.ph || ''))?.text || s.shapes.find((x) => x.text)?.text?.split('\n')[0] || '';

export { unesc };

/* ---------- looking for trouble ---------- */

/** Problems a person would see on a slide, found from the numbers: a shape off the slide, shapes on top of each other, text that will not fit its box. */
export function check(m, { only } = {}) {
  const out = [], { w, h } = m.size;
  for (const s of m.slides) {
    if (only && s.n !== only) continue;
    const shapes = s.shapes.filter((x) => x.x !== undefined && x.kind !== 'line');
    for (const x of shapes) {
      if (x.x < -1 || x.y < -1 || x.x + x.w > w + 1 || x.y + x.h > h + 1) out.push({ slide: s.n, shape: x.id, problem: 'off-slide', detail: `${x.name || x.kind} sticks out of the slide (${Math.round(x.x)},${Math.round(x.y)} ${Math.round(x.w)}x${Math.round(x.h)} on a ${Math.round(w)}x${Math.round(h)} slide)` });
      if (x.paras && x.text && !x.scale) {
        const pad = (x.ins?.l ?? 7.2) + (x.ins?.r ?? 7.2), padV = (x.ins?.t ?? 3.6) + (x.ins?.b ?? 3.6), avail = Math.max(10, x.w - pad); let height = padV;
        for (const p of x.paras) { const sz = Math.max(...p.runs.map((r) => r.f.sz || 18), 1), indent = (p.marL || 0), chars = Math.max(1, Math.floor((avail - indent) / (sz * 0.5))), lines = p.text ? p.text.split('\n').reduce((n, l) => n + Math.max(1, Math.ceil(l.length / chars)), 0) : 1; height += lines * sz * 1.2; }
        if (height > x.h * 1.15 + 4) out.push({ slide: s.n, shape: x.id, problem: 'text-overflow', detail: `the text of ${x.name || 'a shape'} needs about ${Math.round(height)}pt of height but the box is ${Math.round(x.h)}pt` });
      }
    }
    for (let i = 0; i < shapes.length; i++) for (let j = i + 1; j < shapes.length; j++) {
      const a = shapes[i], b = shapes[j]; if (a.ph && b.ph && a.ph === b.ph) continue;
      const ox = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x), oy = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y);
      if (ox > 4 && oy > 4 && ox * oy > 0.15 * Math.min(a.w * a.h, b.w * b.h) && (a.text || b.text || a.kind === 'pic' || b.kind === 'pic') && !(a.kind === 'shape' && !a.text) && !(b.kind === 'shape' && !b.text)) out.push({ slide: s.n, shape: a.id, problem: 'overlap', detail: `${a.name || a.kind} and ${b.name || b.kind} overlap` });
    }
  }
  return out;
}
