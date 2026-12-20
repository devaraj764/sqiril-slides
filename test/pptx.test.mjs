import test from 'node:test';
import assert from 'node:assert/strict';
import { makeDeck } from './fixture.mjs';
const { model } = await import('../src/office/pptx.js');

test('the slides come in order with the deck size and layouts', () => {
  const m = model(makeDeck());
  assert.deepEqual(m.size, { w: 720, h: 540 }); assert.deepEqual(m.slides.map((s) => s.n), [1, 2, 3]); assert.deepEqual(m.layouts, ['Title Slide', 'Title and Content']);
  assert.equal(m.slides[0].layout, 'Title Slide'); assert.equal(m.slides[1].layout, 'Title and Content');
});

test('placeholders take their position from the layout, then the master', () => {
  const m = model(makeDeck()), s1 = m.slides[0].shapes, s2 = m.slides[1].shapes;
  assert.deepEqual([s1[0].x, s1[0].y, s1[0].w, s1[0].h], [60, 180, 600, 100]); // from the layout
  assert.deepEqual([s2[0].x, s2[0].y, s2[0].w, s2[0].h], [50, 30, 620, 80]); // from the master
  assert.deepEqual([s2[1].x, s2[1].w], [50, 380]); // its own
  assert.equal(s1[0].ph, 'ctrTitle');
});

test('text, runs and the look the master gives them: theme font and colour, sizes, bullets and levels', () => {
  const m = model(makeDeck()), sub = m.slides[0].shapes[1], title = m.slides[0].shapes[0];
  assert.equal(sub.text, 'Revenue grew in March'); assert.deepEqual(sub.paras[0].runs.map((r) => r.text), ['Revenue ', 'grew', ' in March']); assert.equal(sub.paras[0].runs[1].f.b, true);
  assert.equal(title.paras[0].runs[0].f.sz, 44); assert.equal(title.paras[0].runs[0].f.ff, 'Georgia'); assert.equal(title.paras[0].runs[0].f.c, '#1f3864'); assert.equal(title.paras[0].runs[0].f.b, true);
  const body = m.slides[1].shapes[1]; assert.equal(body.text, 'Grow the team\nShip the app\nDocs first');
  assert.equal(body.paras[0].bu, '•'); assert.equal(body.paras[0].runs[0].f.sz, 28); assert.equal(body.paras[2].lvl, 1); assert.equal(body.paras[2].runs[0].f.sz, 24);
});

test('plain shapes, pictures and tables are described, with fills, lines and the picture part', () => {
  const m = model(makeDeck()), [, , call, pic] = m.slides[1].shapes;
  assert.equal(call.name, 'Callout'); assert.equal(call.geom, 'roundRect'); assert.equal(call.fill, '#ffee00'); assert.deepEqual(call.line, { c: '#333333', w: 1.5 }); assert.equal(call.paras[0].runs[0].f.sz, 20);
  assert.equal(pic.kind, 'pic'); assert.equal(pic.media, 'ppt/media/image1.png'); assert.equal(pic.alt, 'The logo'); assert.deepEqual([pic.x, pic.y, pic.w, pic.h], [460, 260, 100, 100]);
  const t = m.slides[2].shapes[1]; assert.equal(t.kind, 'table'); assert.deepEqual(t.table.grid, [200, 200]); assert.deepEqual(t.table.rows.map((r) => r.cells.map((c) => c.text)), [['Month', 'Sales'], ['March', '120']]);
});

test('the slide background, the master\'s decoration and the speaker notes', () => {
  const m = model(makeDeck());
  assert.equal(m.slides[0].bg, '#ffffff'); assert.deepEqual(m.slides[0].back.map((b) => [b.name, b.fill, b.y]), [['Brand bar', '#4472c4', 520]]);
  assert.equal(m.slides[0].notes, 'Say hello first.'); assert.equal(m.slides[1].notes, '');
});

test('a file that is not a deck is refused with a sentence', () => { assert.throws(() => model(Buffer.from('nope')), /not a PowerPoint/); });
