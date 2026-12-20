import { test } from 'node:test';
import assert from 'node:assert/strict';
import { model } from '../src/office/pptx.js';
import { edit } from '../src/office/slideedit.js';
import { newDeck, PALETTES, RATIOS } from '../src/office/template.js';
import { unzip } from '../src/office/extract.js';

test('a new deck opens as one title slide with six layouts at the chosen size', () => {
  const m = model(newDeck({ title: 'Plan & goals', subtitle: 'Q3' }));
  assert.equal(m.slides.length, 1); assert.deepEqual(m.size, { w: 960, h: 540 });
  assert.deepEqual(m.layouts, ['Title Slide', 'Title and Content', 'Section Header', 'Two Content', 'Title Only', 'Blank']);
  assert.deepEqual(m.slides[0].shapes.map((s) => s.text), ['Plan & goals', 'Q3']);
  assert.deepEqual(model(newDeck({ ratio: '4:3' })).size, { w: 720, h: 540 });
});

test('the title and body placeholders have positions, sizes and colours from the master and theme', () => {
  const s = model(newDeck({ title: 'Hello' })).slides[0], t = s.shapes[0];
  assert.ok(t.x > 0 && t.w > 600 && t.h > 80, JSON.stringify([t.x, t.y, t.w, t.h]));
  assert.equal(t.paras[0].runs[0].f.sz, 54); assert.equal(t.paras[0].al, 'ctr'); assert.equal(t.paras[0].runs[0].f.c.toLowerCase(), `#${PALETTES.blue.dk2.toLowerCase()}`);
  assert.equal(s.back.find((b) => b.name === 'Accent bar').fill.toLowerCase(), `#${PALETTES.blue.a[0].toLowerCase()}`);
});

test('every layout can be used for a new slide, and the notes can be written', () => {
  let buf = newDeck();
  for (const name of ['Title and Content', 'Section Header', 'Two Content', 'Title Only', 'Blank', 'Title Slide']) {
    const r = edit(buf, [{ op: 'addslide', layout: name, title: `T ${name}`, body: 'One\nTwo' }]); assert.ok(r.buf, `${name}: ${r.notes.join(' ')}`); buf = r.buf;
  }
  const m = model(buf); assert.equal(m.slides.length, 7);
  assert.equal(m.slides[1].layout, 'Title and Content'); assert.equal(m.slides[1].shapes[1].paras.length, 2);
  const n = edit(buf, [{ op: 'notes', slide: 2, text: 'Say this.' }]); assert.ok(n.buf, n.notes.join(' ')); assert.equal(model(n.buf).slides[1].notes, 'Say this.');
});

test('the dark palette gives a dark background and light text; a font and ratio are used', () => {
  const m = model(newDeck({ palette: 'dark', font: 'Georgia', ratio: '4:3', title: 'Night' })), t = m.slides[0].shapes[0];
  assert.match(m.slides[0].bg, /^#(1[0-9a-f]){1}/i); assert.equal(t.paras[0].runs[0].f.c.toLowerCase(), `#${PALETTES.dark.lt2.toLowerCase()}`); assert.equal(t.paras[0].runs[0].f.ff, 'Georgia');
});

test('bad options are refused with a plain sentence', () => {
  assert.throws(() => newDeck({ ratio: '1:1' }), /ratio is one of/); assert.throws(() => newDeck({ palette: 'neon' }), /palette is one of/); assert.throws(() => newDeck({ font: '<x>' }), /name of a font/);
  assert.ok(Object.keys(RATIOS).length === 2);
});

test('the package lists every part it contains', () => {
  const parts = unzip(newDeck(), () => true), types = parts['[Content_Types].xml'].toString();
  for (const name of Object.keys(parts)) if (/^ppt\/(slides|slideLayouts|slideMasters|theme|notesMasters)\/[^/]+\.xml$/.test(name)) assert.ok(types.includes(`PartName="/${name}"`), name);
});
