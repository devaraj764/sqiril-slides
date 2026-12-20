import test from 'node:test';
import assert from 'node:assert/strict';
import { makeDeck, PNG } from './fixture.mjs';
import { unzip } from '../src/office/extract.js';
const { model } = await import('../src/office/pptx.js');
const { edit, diff, setParaText, formatRange, checkRun } = await import('../src/office/slideedit.js');

const part = (b, n) => unzip(b, (x) => x === n)[n]?.toString('utf8');
const ok = (r) => { assert.ok(r.buf, r.notes.join(' ') || 'nothing changed'); return r.buf; };
const deck = () => makeDeck();

test('set changes the text of a shape and keeps the formatting of the words that did not change', () => {
  const b = ok(edit(deck(), [{ op: 'set', slide: 1, shape: 3, text: 'Revenue grew in April' }]));
  const sub = model(b).slides[0].shapes[1]; assert.equal(sub.text, 'Revenue grew in April');
  assert.deepEqual(sub.paras[0].runs.map((r) => r.text), ['Revenue ', 'grew', ' in April']); assert.equal(sub.paras[0].runs[1].f.b, true); // "grew" is still bold
  assert.equal(part(b, 'ppt/slides/slide3.xml'), part(deck(), 'ppt/slides/slide3.xml')); // other slides untouched, byte for byte
  assert.equal(part(b, 'ppt/slideMasters/slideMaster1.xml'), part(deck(), 'ppt/slideMasters/slideMaster1.xml'));
});

test('set with more or fewer lines adds paragraphs like the last one or removes the rest', () => {
  let b = ok(edit(deck(), [{ op: 'set', slide: 2, shape: 3, text: 'Grow the team\nShip the app\nDocs first\nThen Sheets' }]));
  const body = model(b).slides[1].shapes[1]; assert.equal(body.paras.length, 4); assert.equal(body.paras[3].text, 'Then Sheets'); assert.equal(body.paras[3].lvl, 1); // copies the look of the last paragraph
  b = ok(edit(b, [{ op: 'set', slide: 2, shape: 3, text: 'Only one' }])); assert.equal(model(b).slides[1].shapes[1].text, 'Only one');
  assert.match(edit(deck(), [{ op: 'set', slide: 2, shape: 99, text: 'x' }]).notes.join(' '), /no shape with id 99/);
  assert.match(edit(deck(), [{ op: 'set', slide: 9, shape: 3, text: 'x' }]).notes.join(' '), /no slide 9/);
  assert.match(edit(deck(), [{ op: 'set', slide: 2, shape: 5, text: 'x' }]).notes.join(' '), /picture/);
});

test('setParaText: typing in the middle, at the end, deleting across runs and changing a run keep the other runs\' looks', () => {
  const p = '<a:p><a:r><a:rPr b="1"/><a:t>Bold </a:t></a:r><a:r><a:rPr i="1"/><a:t>italic</a:t></a:r><a:endParaRPr lang="en-US"/></a:p>';
  assert.equal(setParaText(p, 'Bold italics'), '<a:p><a:r><a:rPr b="1"/><a:t>Bold </a:t></a:r><a:r><a:rPr i="1"/><a:t>italics</a:t></a:r><a:endParaRPr lang="en-US"/></a:p>');
  assert.equal(setParaText(p, 'Bolder'), '<a:p><a:r><a:rPr b="1"/><a:t>Bolder</a:t></a:r><a:endParaRPr lang="en-US"/></a:p>'); // the italic run is emptied away
  assert.equal(setParaText(p, 'Bold & <ital>'), '<a:p><a:r><a:rPr b="1"/><a:t>Bold </a:t></a:r><a:r><a:rPr i="1"/><a:t>&amp; &lt;ital&gt;</a:t></a:r><a:endParaRPr lang="en-US"/></a:p>');
  assert.equal(setParaText(p, ''), '<a:p><a:endParaRPr lang="en-US"/></a:p>');
  assert.equal(setParaText('<a:p><a:endParaRPr lang="en-US" sz="2000"/></a:p>', 'New'), '<a:p><a:r><a:rPr lang="en-US" sz="2000"/><a:t>New</a:t></a:r><a:endParaRPr lang="en-US" sz="2000"/></a:p>');
  const br = '<a:p><a:r><a:t>One</a:t></a:r><a:br/><a:r><a:t>Two</a:t></a:r></a:p>';
  assert.equal(setParaText(br, 'One\u000bTwo!'), '<a:p><a:r><a:t>One</a:t></a:r><a:br/><a:r><a:t>Two!</a:t></a:r></a:p>'); // the line break stays
});

test('replace works across a deck, inside runs split by formatting, in tables and notes are left alone', () => {
  const b = ok(edit(deck(), [{ op: 'replace', find: 'march', replace: 'May' }]));
  const m = model(b); assert.equal(m.slides[0].shapes[1].text, 'Revenue grew in May'); assert.equal(m.slides[2].shapes[1].table.rows[1].cells[0].text, 'May');
  assert.equal(m.slides[0].shapes[1].paras[0].runs[1].f.b, true);
  const only = ok(edit(deck(), [{ op: 'replace', find: 'Goals', replace: 'Aims', slide: 2 }])); assert.equal(model(only).slides[1].shapes[0].text, 'Aims');
  assert.match(edit(deck(), [{ op: 'replace', find: 'zzz', replace: 'y' }]).notes.join(' '), /not found/);
  assert.deepEqual(edit(deck(), [{ op: 'replace', find: 'Goals', replace: 'Aims', matchCase: true, slide: 1 }]).done, []);
});

test('cell sets one table cell', () => {
  const b = ok(edit(deck(), [{ op: 'cell', slide: 3, shape: 4, row: 2, col: 2, text: '150' }]));
  assert.deepEqual(model(b).slides[2].shapes[1].table.rows[1].cells.map((c) => c.text), ['March', '150']);
  assert.match(edit(deck(), [{ op: 'cell', slide: 3, shape: 4, row: 5, col: 1, text: 'x' }]).notes.join(' '), /no row 5/);
});

test('format: bold, size and colour on found words split the run and keep the rest; paragraph sets alignment and bullets', () => {
  const b = ok(edit(deck(), [{ op: 'format', slide: 1, shape: 3, find: 'Revenue', set: { i: true, sz: 30, c: '#cc0000', ff: 'Arial' } }]));
  const sub = model(b).slides[0].shapes[1], r = sub.paras[0].runs;
  assert.deepEqual(r.map((x) => x.text), ['Revenue', ' ', 'grew', ' in March']); // the first run was split at the word's end
  assert.equal(r[0].f.i, true); assert.equal(r[0].f.sz, 30); assert.equal(r[0].f.c, '#cc0000'); assert.equal(r[0].f.ff, 'Arial'); assert.notEqual(r[1].f.sz, 30); assert.equal(r[2].f.b, true);
  assert.match(part(b, 'ppt/slides/slide1.xml'), /<a:rPr lang="en-US" i="1" sz="3000"><a:solidFill><a:srgbClr val="cc0000"\/><\/a:solidFill><a:latin typeface="Arial"\/><\/a:rPr>/);
  const c = ok(edit(deck(), [{ op: 'paragraph', slide: 2, shape: 3, paragraph: 1, set: { al: 'center', bullet: 'none' } }, { op: 'paragraph', slide: 2, shape: 3, paragraph: 2, set: { bullet: 'number', lvl: 1 } }]));
  const body = model(c).slides[1].shapes[1]; assert.equal(body.paras[0].al, 'ctr'); assert.equal(body.paras[0].bu, undefined); assert.equal(body.paras[1].bu, 'num'); assert.equal(body.paras[1].lvl, 1);
  assert.match(String(checkRun({ sz: 9999 })), /points/); assert.match(String(checkRun({ c: 'red' })), /colour/); assert.match(edit(deck(), [{ op: 'format', slide: 1, shape: 3, set: { zz: 1 } }]).notes.join(' '), /Unknown look/);
});

test('move and style change a shape\'s box, fill and outline; a placeholder that inherits its place gets the rest of it from there', () => {
  const b = ok(edit(deck(), [{ op: 'move', slide: 2, shape: 4, x: 400, y: 100 }, { op: 'style', slide: 2, shape: 4, fill: '#00aa00', line: 'none' }]));
  const call = model(b).slides[1].shapes[2]; assert.deepEqual([call.x, call.y, call.w, call.h], [400, 100, 200, 80]); assert.equal(call.fill, '#00aa00'); assert.equal(call.line.c, 'none');
  const inh = model(ok(edit(deck(), [{ op: 'move', slide: 2, shape: 2, x: 10 }]))).slides[1].shapes[0]; assert.deepEqual([inh.x, inh.y, inh.w, inh.h], [10, 30, 620, 80]); // a placeholder that took its place from the master keeps the rest of it
  const c = ok(edit(deck(), [{ op: 'move', slide: 2, shape: 2, x: 10, y: 20, w: 300, h: 50 }])); assert.deepEqual([model(c).slides[1].shapes[0].x, model(c).slides[1].shapes[0].w], [10, 300]);
  const d = ok(edit(deck(), [{ op: 'move', slide: 2, shape: 4, rot: 15 }])); assert.equal(model(d).slides[1].shapes[2].rot, 15);
  assert.match(edit(deck(), [{ op: 'style', slide: 2, shape: 4, fill: 'blue' }]).notes.join(' '), /colour/);
  assert.match(part(ok(edit(deck(), [{ op: 'style', slide: 2, shape: 4, fill: '#00aa00' }])), 'ppt/slides/slide2.xml'), /<a:prstGeom prst="roundRect">[\s\S]*?<\/a:prstGeom><a:solidFill><a:srgbClr val="00aa00"\/><\/a:solidFill><a:ln w="19050">/); // fill sits between the geometry and the line
});

test('text boxes, shapes and pictures are added with new ids; a picture gets a media part, a type and a relationship', () => {
  const b = ok(edit(deck(), [{ op: 'addtext', slide: 1, text: 'Hello\nthere', x: 40, y: 400, w: 300, h: 60, size: 24, bold: true, color: '#336699', al: 'center' }, { op: 'addshape', slide: 1, geom: 'ellipse', x: 400, y: 400, w: 100, h: 100, fill: '#ff0000' }, { op: 'addpicture', slide: 1, bytes: PNG, x: 500, y: 20, w: 80, alt: 'Tiny' }]));
  const sh = model(b).slides[0].shapes, tb = sh.find((s) => s.name.startsWith('TextBox'));
  assert.equal(tb.text, 'Hello\nthere'); assert.deepEqual([tb.x, tb.y, tb.w], [40, 400, 300]); assert.equal(tb.paras[0].runs[0].f.sz, 24); assert.equal(tb.paras[0].al, 'ctr'); assert.equal(tb.paras[0].runs[0].f.c, '#336699');
  assert.deepEqual(sh.map((s) => s.id), [2, 3, 4, 5, 6]); assert.equal(sh[3].geom, 'ellipse');
  const pic = sh[4]; assert.equal(pic.kind, 'pic'); assert.equal(pic.alt, 'Tiny'); assert.deepEqual([pic.w, pic.h], [80, 80]); assert.equal(pic.media, 'ppt/media/image2.png');
  assert.ok(unzip(b, (x) => x === 'ppt/media/image2.png')['ppt/media/image2.png'].equals(PNG)); assert.match(part(b, 'ppt/slides/_rels/slide1.xml.rels'), /Type="[^"]*\/image" Target="..\/media\/image2.png"/);
  assert.match(edit(deck(), [{ op: 'addpicture', slide: 1, bytes: Buffer.from('not a picture, really not') }]).notes.join(' '), /PNG, JPEG or GIF/);
  assert.match(edit(deck(), [{ op: 'addshape', slide: 1, geom: 'dodecahedron' }]).notes.join(' '), /Unknown shape/);
});

test('deleteshape removes a shape', () => {
  const b = ok(edit(deck(), [{ op: 'deleteshape', slide: 2, shape: 5 }])); assert.deepEqual(model(b).slides[1].shapes.map((s) => s.id), [2, 3, 4]);
});

test('slides: added from a layout with a title and body, duplicated, moved and deleted; numbers in one call are the slides as they were', () => {
  let b = ok(edit(deck(), [{ op: 'addslide', after: 1, layout: 'Title and Content', title: 'Agenda', body: 'One\nTwo' }]));
  let m = model(b); assert.equal(m.slides.length, 4); assert.equal(m.slides[1].layout, 'Title and Content'); assert.equal(m.slides[1].shapes[0].text, 'Agenda'); assert.equal(m.slides[1].shapes[1].text, 'One\nTwo');
  assert.equal(m.slides[1].shapes[0].x, 50); assert.equal(m.slides[1].shapes[1].paras[0].bu, '•'); // takes its place and bullets from the layout and master
  assert.deepEqual(m.slides.map((s) => s.id), [256, 259, 257, 258]); assert.match(part(b, '[Content_Types].xml'), /PartName="\/ppt\/slides\/slide4.xml"/);
  b = ok(edit(deck(), [{ op: 'duplicate', slide: 2 }])); m = model(b); assert.equal(m.slides.length, 4); assert.equal(m.slides[2].shapes[1].text, m.slides[1].shapes[1].text); assert.equal(m.slides[2].shapes[3].media, 'ppt/media/image1.png');
  b = ok(edit(deck(), [{ op: 'moveslide', slide: 3, to: 1 }])); assert.deepEqual(model(b).slides.map((s) => s.shapes[0].text), ['Numbers', 'Quarterly plan', 'Goals']);
  b = ok(edit(deck(), [{ op: 'deleteslide', slide: 1 }, { op: 'set', slide: 2, shape: 2, text: 'Aims' }])); m = model(b); assert.deepEqual(m.slides.map((s) => s.shapes[0].text), ['Aims', 'Numbers']); // slide 2 was Goals before the delete
  assert.equal(part(b, 'ppt/slides/slide1.xml'), undefined); assert.equal(part(b, 'ppt/notesSlides/notesSlide1.xml'), undefined); assert.doesNotMatch(part(b, '[Content_Types].xml'), /slide1.xml|notesSlide1/);
  assert.match(edit(deck(), [{ op: 'deleteslide', slide: 1 }, { op: 'deleteslide', slide: 2 }, { op: 'deleteslide', slide: 3 }]).notes.join(' '), /at least one slide/);
  assert.match(edit(deck(), [{ op: 'addslide', layout: 'Nope' }]).notes.join(' '), /Unknown layout/);
});

test('notes change the speaker notes, creating a notes page when there is none', () => {
  let b = ok(edit(deck(), [{ op: 'notes', slide: 1, text: 'Say hello, then the plan.' }])); assert.equal(model(b).slides[0].notes, 'Say hello, then the plan.');
  b = ok(edit(deck(), [{ op: 'notes', slide: 2, text: 'Mention the logo.' }])); assert.equal(model(b).slides[1].notes, 'Mention the logo.');
  assert.match(part(b, 'ppt/slides/_rels/slide2.xml.rels'), /notesSlide/); assert.match(part(b, '[Content_Types].xml'), /notesSlide2.xml/);
  assert.match(edit(makeDeck({ withNotes: false }), [{ op: 'notes', slide: 1, text: 'x' }]).notes.join(' '), /no notes master/);
});

test('diff names what changed between two decks: text, look, moves, slides and notes', () => {
  const a = model(deck()), b = model(ok(edit(deck(), [{ op: 'set', slide: 1, shape: 2, text: 'Plan 2' }, { op: 'format', slide: 2, shape: 3, set: { b: true } }, { op: 'move', slide: 2, shape: 4, x: 10 }, { op: 'addtext', slide: 3, text: 'Hi' }, { op: 'deleteslide', slide: 3 }, { op: 'notes', slide: 1, text: 'Changed' }])));
  const d = diff(a, b).map((c) => `${c.kind} ${c.what}${c.slide ? ` s${c.slide}` : ''}${c.shape ? ` #${c.shape}` : ''}${c.look ? ' look' : ''}`);
  assert.deepEqual(d, ['removed slide s3', 'changed title s1 #2'.replace('title', 'shape'), 'changed notes s1', 'changed shape s2 #3 look', 'moved shape s2 #4']);
});

test('nothing changes and nothing is made when the edits do nothing or are wrong', () => {
  assert.equal(edit(deck(), [{ op: 'set', slide: 1, shape: 3, text: 'Revenue grew in March' }]).buf, null);
  assert.match(edit(deck(), [{ op: 'fly' }]).notes.join(' '), /Unknown op/); assert.match(edit(deck(), [null]).notes.join(' '), /needs an "op"/);
  assert.equal(edit(deck(), []).buf, null);
});

test('format with paragraph, from and to changes only those characters', () => {
  const b = ok(edit(deck(), [{ op: 'format', slide: 2, shape: 3, paragraph: 2, from: 0, to: 4, set: { b: true } }]));
  assert.deepEqual(model(b).slides[1].shapes[1].paras[1].runs.map((r) => [r.text, !!r.f.b]), [['Ship', true], [' the app', false]]);
  assert.equal(edit(deck(), [{ op: 'format', slide: 2, shape: 3, paragraph: 2, from: 5, to: 99, set: { b: true } }]).buf, null);
});

const table = (m, n = 3) => m.slides[n - 1].shapes.find((s) => s.kind === 'table').table;
test('table rows can be added (with text, at the end or the top) and deleted', () => {
  const before = table(model(deck()));
  let b = ok(edit(deck(), [{ op: 'addrow', slide: 3, shape: 4, text: ['April', '150'] }]));
  assert.deepEqual(table(model(b)).rows.map((r) => r.cells.map((c) => c.text)).at(-1), ['April', '150']); assert.equal(table(model(b)).rows.length, before.rows.length + 1);
  b = ok(edit(b, [{ op: 'addrow', slide: 3, shape: 4, after: 0, text: ['Header'] }])); assert.deepEqual(table(model(b)).rows[0].cells.map((c) => c.text), ['Header', '']);
  b = ok(edit(b, [{ op: 'deleterow', slide: 3, shape: 4, row: 1 }])); assert.equal(table(model(b)).rows.length, before.rows.length + 1);
  const fr = model(b).slides[2].shapes.find((s) => s.kind === 'table'); assert.ok(Math.abs(fr.h - table(model(b)).rows.reduce((a, r) => a + r.h, 0)) < 1, 'the frame is as tall as its rows');
  assert.equal(edit(deck(), [{ op: 'deleterow', slide: 3, shape: 4, row: 9 }]).buf, null);
});

test('table columns can be added and deleted, and the table keeps its width', () => {
  const m0 = model(deck()), w0 = table(m0).grid.reduce((a, b) => a + b, 0);
  let b = ok(edit(deck(), [{ op: 'addcol', slide: 3, shape: 4, text: ['Costs', '80'] }]));
  const t = table(model(b)); assert.equal(t.grid.length, table(m0).grid.length + 1); assert.ok(Math.abs(t.grid.reduce((a, c) => a + c, 0) - w0) < 0.5, JSON.stringify([t.grid, w0]));
  assert.deepEqual(t.rows.map((r) => r.cells.at(-1).text), ['Costs', '80']); assert.ok(t.rows.every((r) => r.cells.length === t.grid.length));
  b = ok(edit(b, [{ op: 'addcol', slide: 3, shape: 4, after: 0, text: ['No.'] }])); assert.equal(table(model(b)).rows[0].cells[0].text, 'No.'); assert.equal(table(model(b)).rows[0].cells[1].text, 'Month');
  b = ok(edit(b, [{ op: 'deletecol', slide: 3, shape: 4, col: 1 }])); const t2 = table(model(b)); assert.equal(t2.grid.length, table(m0).grid.length + 1); assert.ok(Math.abs(t2.grid.reduce((a, c) => a + c, 0) - w0) < 0.5);
  assert.equal(edit(deck(), [{ op: 'deletecol', slide: 3, shape: 4, col: 7 }]).buf, null);
});

test('rows and columns are refused on a table with merged cells, and on a shape that is not a table', async () => {
  const { unzip } = await import('../src/office/extract.js'), { zip } = await import('../src/office/office.js');
  const parts = unzip(deck(), () => true); parts['ppt/slides/slide3.xml'] = Buffer.from(parts['ppt/slides/slide3.xml'].toString().replace('<a:tc>', '<a:tc gridSpan="2">'));
  const merged = zip(Object.entries(parts).map(([name, data]) => ({ name, data })));
  const r = edit(merged, [{ op: 'addrow', slide: 3, shape: 4 }]); assert.equal(r.buf, null); assert.match(r.notes.join(' '), /merged cells/);
  assert.match(edit(deck(), [{ op: 'addrow', slide: 2, shape: 4 }]).notes.join(' '), /not a table/);
});
