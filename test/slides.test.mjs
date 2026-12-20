import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const root = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'slides-')));
const outside = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'slides-out-')));
process.env.SQIRIL_APP_FOLDERS = root;
const { makeDeck, PNG } = await import('./fixture.mjs');
const tools = Object.fromEntries((await import('../src/tools/slides.js')).default.map((t) => [t.name, t]));
const app = JSON.parse(fs.readFileSync(new URL('../app.json', import.meta.url), 'utf8'));
after(() => { fs.rmSync(root, { recursive: true, force: true }); fs.rmSync(outside, { recursive: true, force: true }); });

const run = (name, args) => tools[name].run(args);
const json = async (name, args) => JSON.parse(await run(name, args));
const file = (n) => path.join(root, n);
const fresh = (n, opts) => { fs.writeFileSync(file(n), makeDeck(opts)); return file(n); };

test('app.json lists exactly the tools the program offers, with the right changes flag, and names a screen', () => {
  const offered = new Map(Object.values(tools).map((t) => [t.name, t]));
  assert.deepEqual([...offered.keys()].sort(), app.tools.map((t) => t.name).sort());
  for (const t of app.tools) assert.equal(t.changes, !offered.get(t.name).readOnly, t.name);
  assert.deepEqual(app.screen, { dir: 'ui', entry: 'index.html', opens: ['.pptx'] }); assert.equal(app.folders, true);
});

test("slides_list finds decks in the allowed folders, newest first, and skips hidden, temporary and Sqiril's own folders", async () => {
  const a = fresh('old.pptx'), b = fresh('new.pptx'); fs.mkdirSync(file('sub')); fs.writeFileSync(file('sub/deep.pptx'), fs.readFileSync(a));
  const t = Date.now() / 1000; fs.utimesSync(a, t - 1000, t - 1000); fs.utimesSync(file('sub/deep.pptx'), t - 500, t - 500); fs.utimesSync(b, t, t);
  for (const bad of ['.hidden.pptx', '~$lock.pptx', 'Sqiril undo/x.pptx', 'node_modules/z.pptx']) { fs.mkdirSync(path.dirname(file(bad)), { recursive: true }); fs.writeFileSync(file(bad), fs.readFileSync(a)); }
  fs.writeFileSync(file('notes.txt'), 'x');
  const r = await json('slides_list', {}); assert.deepEqual(r.files.map((f) => f.name), ['new.pptx', 'deep.pptx', 'old.pptx']); assert.equal(r.more, false);
});

test('slides_read gives slides, shape ids, kinds, text, positions, tables, picture descriptions and notes', async () => {
  const p = fresh('read.pptx'), out = await run('slides_read', { path: p });
  assert.match(out, /^read\.pptx: 3 slides, 720 x 540 pt\. Layouts for new slides: 1 Title Slide, 2 Title and Content\./);
  assert.match(out, /Slide 1 \(Title Slide\)\n  \[2\] title "Quarterly plan"  at 60,180 size 600x100/); assert.match(out, /\[3\] subtitle "Revenue grew in March"/);
  assert.match(out, /notes: "Say hello first\."/); assert.match(out, /\[3\] content "Grow the team\\nShip the app\\nDocs first"/); assert.match(out, /\[5\] picture "The logo"/);
  assert.match(out, /\[4\] table 2x2\n      "Month" \| "Sales"\n      "March" \| "120"/);
  assert.match(await run('slides_read', { path: p, slide: 3 }), /^read\.pptx[^\n]*\nSlide 3 \(Title and Content\)/); assert.doesNotMatch(await run('slides_read', { path: p, slide: 3 }), /Slide 1/);
  assert.match(await run('slides_read', { path: p, slide: 9 }), /no slide 9/);
});

test('slides_apply changes the file in place, keeps what it did not touch, and the change can be undone and kept', async () => {
  const p = fresh('apply.pptx'), before = fs.readFileSync(p);
  const out = await run('slides_apply', { path: p, label: 'Fix the title', edits: [{ op: 'set', slide: 1, shape: 2, text: 'Plan 2027' }] });
  assert.match(out, /Done in apply\.pptx: text of shape 2 on slide 1\. This is change/);
  assert.match(await run('slides_read', { path: p, slide: 1 }), /"Plan 2027"/);
  const ch = await json('slides_changes', { path: p }); assert.equal(ch.turns.length, 1); assert.equal(ch.turns[0].label, 'Fix the title');
  assert.deepEqual(ch.turns[0].changes.map((c) => [c.kind, c.slide, c.shape, c.before, c.after]), [['changed', 1, 2, 'Quarterly plan', 'Plan 2027']]);
  assert.match(await run('slides_undo', { path: p, change: ch.turns[0].id }), /back as it was/); assert.ok(fs.readFileSync(p).equals(before));
  await run('slides_apply', { path: p, edits: [{ op: 'set', slide: 1, shape: 2, text: 'Kept' }] }); const c2 = await json('slides_changes', { path: p }); assert.equal(await run('slides_keep', { path: p, change: c2.turns[0].id }), 'Kept.'); assert.equal((await json('slides_changes', { path: p })).turns.length, 0);
});

test('slides_apply says what it could not do, refuses nonsense and an unknown file, and never leaves a half file', async () => {
  const p = fresh('bad.pptx'), before = fs.readFileSync(p);
  assert.match(await run('slides_apply', { path: p, edits: [{ op: 'set', slide: 1, shape: 99, text: 'x' }] }), /^Nothing was changed\. Not done: Slide 1 has no shape with id 99/);
  assert.match(await run('slides_apply', { path: p, edits: [{ op: 'set', slide: 1, shape: 2, text: 'Ok' }, { op: 'deleteslide', slide: 7 }] }), /Done in bad\.pptx: text of shape 2 on slide 1\. Not done: There is no slide 7/);
  await assert.rejects(run('slides_apply', { path: p, edits: [] }), /Give the edits as a list/); fs.writeFileSync(path.join(outside, 'x.pptx'), makeDeck()); await assert.rejects(run('slides_apply', { path: path.join(outside, 'x.pptx'), edits: [{ op: 'set' }] }), /outside|allowed/);
  await assert.rejects(run('slides_apply', { path: file('notes.txt'), edits: [{ op: 'set' }] }), /PowerPoint/); await assert.rejects(run('slides_apply', { path: p, edits: Array(301).fill({ op: 'set' }) }), /At most 300/);
  assert.ok(fs.readdirSync(root).every((n) => !n.endsWith('.tmp'))); void before;
});

test('slides_apply adds a picture from a file inside the allowed folders only', async () => {
  const p = fresh('pic.pptx'); fs.writeFileSync(file('logo.png'), PNG); fs.writeFileSync(path.join(outside, 'secret.png'), PNG);
  assert.match(await run('slides_apply', { path: p, edits: [{ op: 'addpicture', slide: 1, path: file('logo.png'), x: 10, y: 10, w: 50 }] }), /added a picture/);
  await assert.rejects(run('slides_apply', { path: p, edits: [{ op: 'addpicture', slide: 1, path: path.join(outside, 'secret.png') }] }), /outside|allowed/);
});

test('your own edits can be stepped back and forward in the editor, and not after something else changed the file', async () => {
  const p = fresh('hist.pptx'); assert.deepEqual(await json('slides_history', { path: p }), { canUndo: false, canRedo: false });
  await run('slides_save_edits', { path: p, edits: [{ op: 'set', slide: 1, shape: 2, text: 'One' }] }); await run('slides_save_edits', { path: p, edits: [{ op: 'set', slide: 1, shape: 2, text: 'Two' }] });
  assert.deepEqual(await json('slides_history', { path: p }), { canUndo: true, canRedo: false });
  await run('slides_step_back', { path: p }); assert.match(await run('slides_read', { path: p, slide: 1 }), /"One"/); await run('slides_step_forward', { path: p }); assert.match(await run('slides_read', { path: p, slide: 1 }), /"Two"/);
  await run('slides_apply', { path: p, edits: [{ op: 'set', slide: 1, shape: 2, text: 'Copilot' }] }); await assert.rejects(run('slides_step_back', { path: p }), /changed by something else/);
});

test('slides_media gives a picture of the deck as base64 and refuses any other part', async () => {
  const p = fresh('media.pptx'), r = await json('slides_media', { path: p, part: 'ppt/media/image1.png' }); assert.equal(r.mime, 'image/png'); assert.ok(Buffer.from(r.data, 'base64').equals(PNG));
  for (const bad of ['ppt/slides/slide1.xml', '../etc/passwd', 'ppt/media/../slides/slide1.xml', 'ppt/media/none.png']) assert.deepEqual(await json('slides_media', { path: p, part: bad }), { missing: true });
});

test('slides_check finds a shape off the slide, text that will not fit and shapes on top of each other, from the numbers', async () => {
  const p = fresh('check.pptx'); assert.match(await run('slides_check', { path: p }), /No layout problems/);
  await run('slides_apply', { path: p, edits: [{ op: 'move', slide: 2, shape: 4, x: 600 }, { op: 'addtext', slide: 1, text: 'A very long line of text that cannot possibly fit in such a small box at this size '.repeat(4), x: 20, y: 20, w: 120, h: 20, size: 24 }, { op: 'move', slide: 2, shape: 5, x: 620, y: 150, w: 100, h: 100 }] });
  const out = await run('slides_check', { path: p }); assert.match(out, /slide 2, shape 4: .*sticks out/); assert.match(out, /slide 1, shape \d+: the text of TextBox \d+ needs about/); assert.match(out, /overlap/);
  assert.doesNotMatch(await run('slides_check', { path: p, slide: 3 }), /slide 1|slide 2/);
});

test('slides_create makes a new deck that slides_read and slides_apply work on, and never replaces a file', async () => {
  const made = await run('slides_create', { path: file('fresh.pptx'), title: 'Roadmap', subtitle: '2027', palette: 'green', ratio: '4:3' });
  assert.match(made, /Made .*fresh\.pptx/);
  const read = await run('slides_read', { path: file('fresh.pptx') });
  assert.match(read, /4:3|720 x 540/); assert.match(read, /Layouts for new slides: 1 Title Slide, 2 Title and Content/); assert.match(read, /Roadmap/);
  assert.match(await run('slides_apply', { path: file('fresh.pptx'), label: 'Add agenda', edits: [{ op: 'addslide', layout: 'Title and Content', title: 'Agenda', body: 'One\nTwo' }, { op: 'notes', slide: 1, text: 'Welcome.' }] }), /Done in fresh\.pptx/);
  assert.match(await run('slides_read', { path: file('fresh.pptx'), slide: 2 }), /Agenda/);
  await assert.rejects(run('slides_create', { path: file('fresh.pptx') }), /already exists/);
  await assert.rejects(run('slides_create', { path: path.join(outside, 'x.pptx') }), /allowed|outside|not/i);
  await assert.rejects(run('slides_create', { path: file('notes.txt') }), /right ending/);
  await assert.rejects(run('slides_create', { path: file('wide.pptx'), ratio: '2:1' }), /ratio is one of/);
});

test('slides_create without a path saves Presentation.pptx in the folder, then Presentation (2).pptx', async () => {
  const a = await run('slides_create', {}), b = await run('slides_create', {});
  assert.match(a, /Presentation\.pptx/); assert.match(b, /Presentation \(2\)\.pptx/); assert.ok(fs.existsSync(file('Presentation.pptx')) && fs.existsSync(file('Presentation (2).pptx')));
});
