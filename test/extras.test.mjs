import test from 'node:test';
import assert from 'node:assert/strict';
import { makeDeck } from './fixture.mjs';
import { unzip } from '../src/office/extract.js';
const { model } = await import('../src/office/pptx.js');
const { edit } = await import('../src/office/slideedit.js');

const part = (b, n) => unzip(b, (x) => x === n)[n]?.toString('utf8');
const ok = (r) => { assert.ok(r.buf, r.notes.join(' ') || 'nothing changed'); return r.buf; };
const withBox = () => ok(edit(makeDeck(), [{ op: 'addtext', slide: 1, text: 'Hello link', x: 100, y: 100, w: 200, h: 40 }]));
const boxId = (b) => model(b).slides[0].shapes.find((s) => s.text === 'Hello link').id;

test('a slide background colour, and taking it away', () => {
  const b = ok(edit(makeDeck(), [{ op: 'background', slide: 1, fill: '#1C033C' }])); assert.match(part(b, 'ppt/slides/slide1.xml'), /<p:cSld[^>]*><p:bg><p:bgPr><a:solidFill><a:srgbClr val="1c033c"\/>/);
  const c = ok(edit(b, [{ op: 'background', slide: 1, fill: '#ffffff' }])); assert.equal((part(c, 'ppt/slides/slide1.xml').match(/<p:bg>/g) || []).length, 1);
  const d = ok(edit(c, [{ op: 'background', slide: 1, fill: 'none' }])); assert.doesNotMatch(part(d, 'ppt/slides/slide1.xml'), /<p:bg>/);
  assert.match(edit(makeDeck(), [{ op: 'background', slide: 1, fill: 'red' }]).notes[0], /colour/);
});
test('order sends a shape to the front or back and says when it is already there', () => {
  const b = withBox(), id = boxId(b), ids = (x) => model(x).slides[0].shapes.map((s) => s.id);
  assert.equal(ids(b).at(-1), id);
  const back = ok(edit(b, [{ op: 'order', slide: 1, shape: id, to: 'back' }])); assert.equal(ids(back)[0], id); assert.equal(ids(back).length, ids(b).length);
  const fwd = ok(edit(back, [{ op: 'order', slide: 1, shape: id, to: 'forward' }])); assert.equal(ids(fwd)[1], id);
  assert.match(edit(b, [{ op: 'order', slide: 1, shape: id, to: 'front' }]).notes[0], /already in front/);
  assert.match(edit(b, [{ op: 'order', slide: 1, shape: id, to: 'up' }]).notes[0], /front, back/);
});
test('align lines a shape up on the slide', () => {
  const b = withBox(), id = boxId(b);
  const c = ok(edit(b, [{ op: 'align', slide: 1, shape: id, horizontal: 'center', vertical: 'middle' }])), s = model(c).slides[0].shapes.find((x) => x.id === id);
  assert.equal(Math.round(s.x), 260); assert.equal(Math.round(s.y), 250); // 720 x 540 slide, 200 x 40 box
  const r = ok(edit(b, [{ op: 'align', slide: 1, shape: id, horizontal: 'right' }])); assert.equal(Math.round(model(r).slides[0].shapes.find((x) => x.id === id).x), 520);
  assert.match(edit(b, [{ op: 'align', slide: 1, shape: id }]).notes[0], /needs horizontal/);
  assert.match(edit(b, [{ op: 'align', slide: 1, shape: 99, horizontal: 'center' }]).notes[0], /no shape with id 99/);
});
test('a link on the words, on a paragraph, on the whole shape, and taking it away', () => {
  const b = withBox(), id = boxId(b), x = () => part(b, 'ppt/slides/slide1.xml');
  const t = ok(edit(b, [{ op: 'link', slide: 1, shape: id, paragraph: 1, url: 'https://example.com/a?b=1&c=2' }])), sx = part(t, 'ppt/slides/slide1.xml');
  assert.match(sx, /<a:hlinkClick r:id="rId\d+"\/>/); const rels = part(t, 'ppt/slides/_rels/slide1.xml.rels'); assert.match(rels, /Type="[^"]*\/hyperlink" Target="https:\/\/example.com\/a\?b=1&amp;c=2" TargetMode="External"/);
  const off = ok(edit(t, [{ op: 'link', slide: 1, shape: id, paragraph: 1, url: '' }])); assert.doesNotMatch(part(off, 'ppt/slides/slide1.xml'), /hlinkClick/);
  const whole = ok(edit(b, [{ op: 'link', slide: 1, shape: id, url: 'mailto:a@b.co' }])); assert.match(part(whole, 'ppt/slides/slide1.xml'), /<p:cNvPr[^>]*><a:hlinkClick r:id="rId\d+"\/><\/p:cNvPr>/);
  assert.match(edit(b, [{ op: 'link', slide: 1, shape: id, url: 'javascript:alert(1)' }]).notes[0], /http:\/\/, https:\/\/ or mailto:/);
  assert.match(edit(b, [{ op: 'link', slide: 1, shape: id, paragraph: 9, url: 'https://x.co' }]).notes[0], /no text/);
  void x;
});

// the read and export tools, through the tool functions
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
const root = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'slides-x-')));
process.env.SQIRIL_APP_FOLDERS = root;
const tools = Object.fromEntries((await import('../src/tools/slides.js')).default.map((t) => [t.name, t]));
test('outline, find and export', async () => {
  const f = path.join(root, 'd.pptx'); fs.writeFileSync(f, makeDeck());
  const o = await tools.slides_outline.run({ path: f }); assert.match(o, /3 slides/); assert.match(o, /1\. Quarterly plan \[Title Slide; 2 shapes, notes\]/); assert.match(o, /3\. Numbers .*table/);
  assert.match(await tools.slides_find.run({ path: f, text: 'REVENUE' }), /1 place[\s\S]*slide 1, shape 3/); assert.match(await tools.slides_find.run({ path: f, text: 'REVENUE', matchCase: true }), /is not in/);
  assert.match(await tools.slides_find.run({ path: f, text: 'Sales' }), /row 1, column 2/);
  const r = await tools.slides_export.run({ path: f }); assert.match(r, /Saved d \(outline\)\.md \(3 slides\)/);
  const md = fs.readFileSync(path.join(root, 'd (outline).md'), 'utf8'); assert.match(md, /^## 1\. Quarterly plan/m); assert.match(md, /^- Grow the team\n- Ship the app/m); assert.match(md, /^\| Month \| Sales \|\n\| --- \| --- \|/m); assert.match(md, /^> Say hello first\./m);
  await assert.rejects(() => tools.slides_export.run({ path: f }), /already exists/);
  fs.rmSync(root, { recursive: true, force: true });
});
