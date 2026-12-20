// The Slides tools. The Copilot uses slides_read, slides_apply, slides_check, slides_changes, slides_undo and slides_keep; the editor screen uses slides_list,
// slides_load, slides_version, slides_save_edits, slides_media and the history tools. Every change to a file goes through the SDK's saveFile, so it can be undone or kept.
// A file is changed in place (patched, so what the app does not touch stays byte for byte); the old version is kept in "Sqiril undo".
import fs from 'node:fs';
import path from 'node:path';
import { allowed, changes, input, output, resolveInside } from '../sdk/index.js';
import { check, diff, edit } from '../office/slideedit.js';
import { layoutList, model, open as openPkg } from '../office/pptx.js';
import * as history from '../office/history.js';
import { FONTS, newDeck, PALETTES, RATIOS } from '../office/template.js';

const PPTX = /\.pptx$/i, PICTURE = /\.(png|jpe?g|gif)$/i;
const SKIP = new Set(['node_modules', '.git', 'Sqiril undo', 'Deleted by Sqiril']);
const LIST_MAX = 200, WALK_MAX = 20000, DEPTH = 5, LOAD_MAX = 3_000_000, READ_MAX = 18_000, EDITS_MAX = 300, TURNS_SHOWN = 5, SHOWN_CHANGES = 120, MEDIA_MAX = 4 * 1024 * 1024;
const prop = { type: 'string', description: 'The full path of the .pptx file.' };
const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml' };

function openDeck(p) { const f = input(p, PPTX, 'PowerPoint (.pptx) file'); const buf = fs.readFileSync(f); return { f, buf, m: model(buf) }; }

/** Apply edits to the file and save the result as one undoable change. */
function apply(p, edits, source, label) {
  const { f, buf } = openDeck(p);
  if (Array.isArray(edits)) edits = edits.map((e) => (e && e.op === 'addpicture' ? (typeof e.path === 'string' ? { ...e, bytes: fs.readFileSync(input(e.path, PICTURE, 'picture file')), path: undefined } : typeof e.data === 'string' ? { ...e, bytes: Buffer.from(e.data, 'base64'), data: undefined } : e) : e));
  if (!Array.isArray(edits) || !edits.length) throw new Error('Give the edits as a list, like { "op": "set", "slide": 2, "shape": 3, "text": "..." }.');
  if (edits.length > EDITS_MAX) throw new Error(`At most ${EDITS_MAX} edits in one go.`);
  const r = edit(buf, edits), notes = r.notes.length ? ` Not done: ${r.notes.join(' ')}` : '';
  if (!r.buf) return `Nothing was changed.${notes || ' It was already like that.'}`;
  const saved = changes.saveFile(f, r.buf, { source, label });
  if (source === 'you') { try { history.record(f, buf, r.buf); } catch { /* the edit is saved; only its undo is lost */ } }
  return `Done in ${path.basename(f)}: ${r.done.join('; ')}.${notes} This is change ${saved.turn}: say so if the person wants it undone.`;
}

/** The .pptx files in the allowed folders, newest first. */
function list() {
  const out = []; let seen = 0;
  const walk = (dir, depth) => {
    let entries; try { entries = fs.readdirSync(dir, { withFileTypes: true }); } catch { return; }
    for (const e of entries) {
      if (++seen > WALK_MAX) return;
      if (e.name.startsWith('.') || e.name.startsWith('~$') || SKIP.has(e.name)) continue;
      const full = path.join(dir, e.name);
      if (e.isDirectory()) { if (depth < DEPTH) walk(full, depth + 1); } else if (e.isFile() && PPTX.test(e.name)) { try { const st = fs.statSync(full); out.push({ path: full, name: e.name, modified: st.mtimeMs, size: st.size }); } catch { /* gone */ } }
    }
  };
  for (const root of allowed()) walk(root, 0);
  out.sort((x, y) => y.modified - x.modified);
  return { files: out.slice(0, LIST_MAX), more: out.length > LIST_MAX };
}

const q = (t) => JSON.stringify(t);
const KINDS = { title: 'title', ctrTitle: 'title', subTitle: 'subtitle', body: 'content', dt: 'date', ftr: 'footer', sldNum: 'slide number', pic: 'picture placeholder', obj: 'content' };
function describeShape(s) {
  const where = s.x === undefined ? '' : `  at ${Math.round(s.x)},${Math.round(s.y)} size ${Math.round(s.w)}x${Math.round(s.h)}`;
  const what = s.ph ? KINDS[s.ph] || s.ph : s.kind === 'pic' ? 'picture' : s.kind === 'table' ? `table ${s.table.rows.length}x${s.table.grid.length}` : s.kind === 'group' ? 'group' : s.kind === 'other' ? s.what || 'object' : s.kind === 'line' ? 'line' : s.geom ? `shape ${s.geom}` : s.text !== undefined && !s.fill ? 'text box' : 'shape';
  let body = '';
  if (s.kind === 'table') body = `\n      ${s.table.rows.map((r) => r.cells.map((c) => q(c.text)).join(' | ')).join('\n      ')}`;
  else if (s.kind === 'pic') body = s.alt ? ` ${q(s.alt)}` : '';
  else if (s.text) body = ` ${q(s.text.replace(/\u000b/g, '\n'))}`;
  return `  [${s.id}] ${what}${body}${where}`;
}

export default [
  {
    name: 'slides_list', readOnly: true,
    description: 'List the PowerPoint files (.pptx) in the folders you allowed, newest first, as JSON: path, name, modified, size. It is what the Slides screen shows when it opens.',
    inputSchema: { type: 'object', properties: {} },
    run: async () => JSON.stringify(list()),
  },
  {
    name: 'slides_create',
    description: `Make a new, empty PowerPoint deck to fill with slides_apply: a theme, a master, six layouts (${'Title Slide, Title and Content, Section Header, Two Content, Title Only, Blank'}), a notes master and one title slide. path is the full path to save to, a .pptx file inside a folder you may use; leave it out to save "Presentation.pptx" in the first folder (an existing file is never replaced). title and subtitle fill the first slide. ratio is ${Object.keys(RATIOS).join(' or ')} (default 16:9), palette one of ${Object.keys(PALETTES).join(', ')} (default blue), font a font name such as ${FONTS.slice(0, 4).join(', ')} (default Calibri). The look is plain and clean; for a designed deck, use a template the person gives you and slides_apply on a copy of it.`,
    inputSchema: { type: 'object', properties: { path: { type: 'string', description: 'The full path of the new .pptx file.' }, title: { type: 'string' }, subtitle: { type: 'string' }, ratio: { type: 'string', enum: Object.keys(RATIOS) }, palette: { type: 'string', enum: Object.keys(PALETTES) }, font: { type: 'string' } } },
    run: async ({ path: p, title, subtitle, ratio, palette, font }) => {
      for (const [k, v] of Object.entries({ title, subtitle })) if (v !== undefined && (typeof v !== 'string' || v.length > 2000)) throw new Error(`${k} is text of at most 2000 characters.`);
      let target = p;
      if (!target) {
        const root = allowed()[0]; if (!root) throw new Error('No folder was given to this app. Add one on its page in Sqiril.');
        for (let n = 1; ; n++) { target = path.join(root, n === 1 ? 'Presentation.pptx' : `Presentation (${n}).pptx`); if (!fs.existsSync(target)) break; if (n > 999) throw new Error('Too many presentations here: give a name.'); }
      }
      const buf = newDeck({ ratio, palette, font, title, subtitle }), f = output({ to: target, kind: PPTX, what: 'PowerPoint file' }); // the options are checked before the path
      fs.writeFileSync(f, buf);
      return `Made ${f}: an empty ${ratio || '16:9'} deck with one title slide. Add slides with slides_apply (addslide with a layout, title and body), and look at slides_read for the layout names.`;
    },
  },
  {
    name: 'slides_load', readOnly: true,
    description: 'For the Slides screen: a whole deck as JSON (slide size, every slide with its shapes, their positions, text and looks, the speaker notes, and the layouts). It is large: the Copilot should use slides_read instead.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => {
      const f = input(p, PPTX, 'PowerPoint (.pptx) file'), buf = fs.readFileSync(f), m = model(buf), st = fs.statSync(f);
      let json = JSON.stringify({ path: f, name: path.basename(f), mtimeMs: st.mtimeMs, size: st.size, ...m });
      let cut = false; while (json.length > LOAD_MAX && m.slides.length > 1) { m.slides.length = Math.max(1, Math.floor(m.slides.length * 0.8)); cut = true; json = JSON.stringify({ path: f, name: path.basename(f), mtimeMs: st.mtimeMs, size: st.size, ...m, cut }); }
      return json;
    },
  },
  {
    name: 'slides_version', readOnly: true,
    description: 'When a file last changed (and its size), as JSON. The Slides screen asks every few seconds to notice that the Copilot changed the file.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => { const st = fs.statSync(input(p, PPTX, 'PowerPoint (.pptx) file')); return JSON.stringify({ mtimeMs: st.mtimeMs, size: st.size }); },
  },
  {
    name: 'slides_read', readOnly: true,
    description: 'Read a PowerPoint deck as text: each slide with its layout, then its shapes as "[id] kind \\"text\\" at x,y size WxH" (points), tables as rows, pictures with their description, and the speaker notes. The slide numbers (from 1) and shape ids are what slides_apply uses. Give slide to read just one slide.',
    inputSchema: { type: 'object', properties: { path: prop, slide: { type: 'integer', description: 'Read only this slide (from 1).' } }, required: ['path'] },
    run: async ({ path: p, slide }) => {
      const { f, m } = openDeck(p), lines = []; let size = 0, stopped = -1;
      const head = `${path.basename(f)}: ${m.slides.length} slide${m.slides.length === 1 ? '' : 's'}, ${Math.round(m.size.w)} x ${Math.round(m.size.h)} pt. Layouts for new slides: ${m.layouts.map((l, i) => `${i + 1} ${l}`).join(', ') || 'none'}.`;
      for (const s of m.slides) {
        if (Number.isInteger(slide) && s.n !== slide) continue;
        const block = [`Slide ${s.n}${s.layout ? ` (${s.layout})` : ''}`, ...s.shapes.map(describeShape), ...(s.notes ? [`  notes: ${q(s.notes)}`] : [])].join('\n');
        if (size + block.length > READ_MAX && lines.length) { stopped = s.n; break; } lines.push(block); size += block.length + 1;
      }
      if (!lines.length) return `${head}\nThere is no slide ${slide}.`;
      return `${head}\n${lines.join('\n')}${stopped > 0 ? `\n[cut at slide ${stopped}: ask for slide: ${stopped} to read on.]` : ''}`;
    },
  },
  {
    name: 'slides_check', readOnly: true,
    description: 'Look for layout problems from the numbers: shapes sticking out of the slide, shapes on top of each other, text that will not fit its box. Use it after changing a deck. Give slide to check just one slide.',
    inputSchema: { type: 'object', properties: { path: prop, slide: { type: 'integer' } }, required: ['path'] },
    run: async ({ path: p, slide }) => {
      const { f, m } = openDeck(p), found = check(m, { only: Number.isInteger(slide) ? slide : undefined });
      return found.length ? `${found.length} thing${found.length === 1 ? '' : 's'} to look at in ${path.basename(f)}:\n${found.slice(0, 60).map((x) => `slide ${x.slide}, shape ${x.shape}: ${x.detail}`).join('\n')}` : `No layout problems found in ${path.basename(f)} (this is checked from the numbers, not from a picture).`;
    },
  },
  {
    name: 'slides_apply', destructive: true,
    description: 'Change a PowerPoint deck you may edit, in place; everything you do not touch stays as it was, and the change can be undone. edits is a list; slide numbers (from 1) are the ones from slides_read as they were before this call, shapes are named by id. Each edit has an "op". Text: "set" (slide, shape, text: the whole new text; lines become paragraphs), "replace" (find, replace, optional slide, shape, matchCase), "cell" (slide, shape: a table, row, col from 1, text), "addrow" (slide, shape, after: a row number, 0 for the top, default the end; text: a list with one string for each column), "deleterow" (slide, shape, row), "addcol" (slide, shape, after, text: one string for each row), "deletecol" (slide, shape, col); the table keeps its width, and a table with merged cells is not changed. Look: "format" (slide, shape, set: { b, i, u, s, sz in points, c "#rrggbb", ff font, va "sup"/"sub"/null }, optional find to format only those words, optional paragraph from 1; with paragraph, from and to are character positions in it), "paragraph" (slide, shape, set: { al left/center/right/justify, bullet bullet/number/none, lvl 0-8 }, optional paragraph), "style" (slide, shape, fill "#rrggbb" or "none", line, lineWidth). Shapes: "move" (slide, shape, x, y, w, h in points, rot in degrees; give any of them), "addtext" (slide, text, x, y, w, h, size, bold, color, al), "addshape" (slide, geom rect/roundRect/ellipse/triangle/diamond/rightArrow/star5/line, x, y, w, h, fill, line), "addpicture" (slide, path of a PNG, JPEG or GIF file, x, y, w, h, alt), "deleteshape" (slide, shape). Slides: "addslide" (after: a slide number, 0 for first, default last; layout: a name or number from slides_read, default "Title and Content"; title; body), "duplicate" (slide), "deleteslide" (slide), "moveslide" (slide, to). "notes" (slide, text) sets the speaker notes. The deck is 720 x 540 points for 4:3 and 960 x 540 for 16:9: slides_read says. Check the result with slides_check.',
    inputSchema: {
      type: 'object',
      properties: { path: prop, label: { type: 'string', description: 'A few words on what this change is, shown to the person.' }, edits: { type: 'array', items: { type: 'object', properties: { op: { type: 'string', enum: ['set', 'replace', 'cell', 'format', 'paragraph', 'style', 'move', 'addtext', 'addshape', 'addpicture', 'deleteshape', 'addslide', 'duplicate', 'deleteslide', 'moveslide', 'notes'] }, slide: { type: 'integer' }, shape: { type: 'integer' }, text: { type: 'string' }, find: { type: 'string' }, replace: { type: 'string' }, matchCase: { type: 'boolean' }, row: { type: 'integer' }, col: { type: 'integer' }, set: { type: 'object' }, paragraph: { type: 'integer' }, fill: { type: 'string' }, line: { type: 'string' }, lineWidth: { type: 'number' }, x: { type: 'number' }, y: { type: 'number' }, w: { type: 'number' }, h: { type: 'number' }, rot: { type: 'number' }, size: { type: 'number' }, bold: { type: 'boolean' }, color: { type: 'string' }, al: { type: 'string' }, geom: { type: 'string' }, path: { type: 'string' }, data: { type: 'string', description: 'For the screen: the picture as base64.' }, from: { type: 'integer' }, to: { type: 'integer' }, alt: { type: 'string' }, after: { type: 'integer' }, layout: {}, title: { type: 'string' }, body: { type: 'string' }, to: { type: 'integer' } }, required: ['op'] } } },
      required: ['path', 'edits'],
    },
    run: async ({ path: p, edits, label }) => apply(p, edits, 'copilot', label),
  },
  {
    name: 'slides_save_edits', destructive: true,
    description: 'For the Slides screen: save what the person did in the editor (same edits as slides_apply). The Copilot should use slides_apply.',
    inputSchema: { type: 'object', properties: { path: prop, edits: { type: 'array', items: { type: 'object' } } }, required: ['path', 'edits'] },
    run: async ({ path: p, edits }) => apply(p, edits, 'you', 'your edits'),
  },
  {
    name: 'slides_media', readOnly: true,
    description: 'For the Slides screen: one picture of a deck as JSON { mime, data } (data is base64), so the editor can show it. part is the picture\'s part name from slides_load (ppt/media/...).',
    inputSchema: { type: 'object', properties: { path: prop, part: { type: 'string' } }, required: ['path', 'part'] },
    run: async ({ path: p, part }) => {
      if (typeof part !== 'string' || !/^ppt\/media\/[\w .-]+$/.test(part)) return JSON.stringify({ missing: true });
      const pkg = openPkg(fs.readFileSync(input(p, PPTX, 'PowerPoint (.pptx) file'))), data = pkg.all[part]; if (!data) return JSON.stringify({ missing: true });
      const ext = /\.([a-z0-9]+)$/i.exec(part)?.[1]?.toLowerCase(), mime = MIME[ext || '']; if (!mime) return JSON.stringify({ unsupported: ext || 'unknown' });
      if (data.length > MEDIA_MAX) return JSON.stringify({ tooBig: data.length });
      return JSON.stringify({ mime, data: data.toString('base64') });
    },
  },
  {
    name: 'slides_history', readOnly: true,
    description: 'For the Slides screen: whether the editor can undo or redo your own last edit, as JSON { canUndo, canRedo }.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => JSON.stringify(history.state(input(p, PPTX, 'PowerPoint (.pptx) file'))),
  },
  {
    name: 'slides_step_back', destructive: true,
    description: 'For the Slides screen: undo your own last edit in the editor. It refuses if the file was changed by something else since. The Copilot\'s changes are undone with slides_undo.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => history.undo(input(p, PPTX, 'PowerPoint (.pptx) file')),
  },
  {
    name: 'slides_step_forward', destructive: true,
    description: 'For the Slides screen: redo what slides_step_back undid, if nothing was edited since.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => history.redo(input(p, PPTX, 'PowerPoint (.pptx) file')),
  },
  {
    name: 'slides_changes', readOnly: true,
    description: 'The Copilot\'s changes to this deck that are neither undone nor kept yet, newest first, as JSON: for each, its id, when, what it said it did, and the slides and shapes it changed, added, moved or removed with their text before and after.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => {
      const { f, m } = openDeck(p), out = [], all = changes.turns(f).filter((x) => x.files.some((y) => y.path === f));
      for (const [k, t] of all.entries()) {
        if (t.source !== 'copilot' || t.kept) continue;
        if (out.length >= TURNS_SHOWN) break;
        let before = null, created = false;
        try { const b = changes.beforeOf(f, t.id, f); if (b) before = model(b); else created = true; } catch { continue; }
        let after = m; if (k > 0) { try { const a = changes.beforeOf(f, all[k - 1].id, f); if (a) after = model(a); } catch { /* the current file will do */ } }
        const d = created ? [] : diff(before, after, SHOWN_CHANGES);
        out.push({ id: t.id, at: t.at, label: t.label, files: t.files.length, created, changes: [...d], more: d.more || 0 });
      }
      return JSON.stringify({ turns: out });
    },
  },
  {
    name: 'slides_undo', destructive: true,
    description: 'Undo one of the Copilot\'s changes (an id from slides_changes): the file goes back as it was before. It refuses if the file was changed after that, unless force is true.',
    inputSchema: { type: 'object', properties: { path: prop, change: { type: 'string', description: 'The id of the change.' }, force: { type: 'boolean' } }, required: ['path', 'change'] },
    run: async ({ path: p, change, force }) => { const f = resolveInside(p); const r = changes.undo(f, String(change), { force: force === true }); return `Undone: ${r.restored.map((x) => path.basename(x)).join(', ')} is back as it was.`; },
  },
  {
    name: 'slides_keep', destructive: true,
    description: 'Accept one of the Copilot\'s changes (an id from slides_changes): it stays, and can no longer be undone.',
    inputSchema: { type: 'object', properties: { path: prop, change: { type: 'string', description: 'The id of the change.' } }, required: ['path', 'change'] },
    run: async ({ path: p, change }) => { changes.keep(resolveInside(p), String(change)); return 'Kept.'; },
  },
];
void layoutList;
