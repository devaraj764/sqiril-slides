// Four more changes to a slide: its background colour, the stacking order of its shapes, aligning a shape on the slide, and a link on a shape or on
// its text. Each is a small pure function over the slide's XML; slideedit.js decides which slide and shape and keeps the package together.
import { esc } from './pptx.js';

/** The slide XML with its background set to a colour (#rrggbb), or taken away (null: it follows the layout again). */
export function setBackground(x, fill) {
  let out = x.replace(/<p:bg>[\s\S]*?<\/p:bg>|<p:bg\s*\/>/, '');
  if (!fill) return out;
  const bg = `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${fill.slice(1).toLowerCase()}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`;
  return out.replace(/(<p:cSld\b[^>]*>)/, `$1${bg}`);
}

/** The shapes (top level, in the order of `slices`) with the one at index i moved: to front | back | forward | backward. Returns the new slide XML, or null when it is already there. */
export function reorder(x, slices, i, to) {
  const n = slices.length, j = to === 'front' ? n - 1 : to === 'back' ? 0 : to === 'forward' ? Math.min(n - 1, i + 1) : Math.max(0, i - 1);
  if (j === i) return null;
  const parts = slices.map((s) => x.slice(s.start, s.end)), gaps = slices.slice(1).map((s, k) => x.slice(slices[k].end, s.start));
  const moved = parts.splice(i, 1)[0]; parts.splice(j, 0, moved);
  let out = x.slice(0, slices[0].start);
  parts.forEach((p, k) => { out += p + (k < gaps.length ? gaps[k] : ''); });
  return out + x.slice(slices[n - 1].end);
}

/** Where a box goes to line up on the slide: h left | center | right, v top | middle | bottom. { x, y } in points (only the ones asked for). */
export function alignOn(box, size, h, v) {
  const out = {};
  if (h) out.x = h === 'left' ? 0 : h === 'right' ? size.w - box.w : (size.w - box.w) / 2;
  if (v) out.y = v === 'top' ? 0 : v === 'bottom' ? size.h - box.h : (size.h - box.h) / 2;
  return out;
}

/** A shape that opens a link when clicked (a picture, a box, a button). rid null takes the link away. */
export function linkShape(sx, rid) {
  let out = sx.replace(/<a:hlinkClick\b[^>]*?\/>|<a:hlinkClick\b[^>]*?>[\s\S]*?<\/a:hlinkClick>/, '');
  if (!rid) return out;
  const tag = `<a:hlinkClick r:id="${rid}"/>`;
  return /<p:cNvPr\b[^>]*?\/>/.test(out) ? out.replace(/<p:cNvPr\b([^>]*?)\/>/, `<p:cNvPr$1>${tag}</p:cNvPr>`) : out.replace(/(<p:cNvPr\b[^>]*?>)/, `$1${tag}`);
}

/** The words of a shape (every run, or those of paragraph k from 1) as a link. rid null takes it away. Returns { sx, runs }. */
export function linkText(sx, rid, k) {
  let runs = 0, at = 0;
  const out = sx.replace(/<a:p(?:\s[^>]*)?>[\s\S]*?<\/a:p>/g, (p) => {
    at++; if (k !== undefined && at !== k) return p;
    return p.replace(/<a:r>[\s\S]*?<\/a:r>|<a:r\s[^>]*>[\s\S]*?<\/a:r>/g, (r) => {
      runs++;
      let x = r.replace(/<a:hlinkClick\b[^>]*?\/>|<a:hlinkClick\b[^>]*?>[\s\S]*?<\/a:hlinkClick>/, '');
      if (!rid) return x;
      const tag = `<a:hlinkClick r:id="${rid}"/>`;
      if (/<a:rPr\b[^>]*?\/>/.test(x)) return x.replace(/<a:rPr\b([^>]*?)\/>/, `<a:rPr$1>${tag}</a:rPr>`);
      if (/<a:rPr\b/.test(x)) return /<a:hlinkMouseOver\b|<a:rtl\b|<a:extLst\b/.test(x.slice(x.indexOf('<a:rPr'), x.indexOf('</a:rPr>'))) ? x.replace(/(<a:hlinkMouseOver\b|<a:rtl\b|<a:extLst\b)/, `${tag}$1`) : x.replace('</a:rPr>', `${tag}</a:rPr>`);
      return x.replace(/^(<a:r\b[^>]*>)/, `$1<a:rPr lang="en-US">${tag}</a:rPr>`);
    });
  });
  return { sx: out, runs };
}
export const isUrl = (u) => typeof u === 'string' && /^(https?:\/\/|mailto:)\S+$/i.test(u.trim());
export { esc };
