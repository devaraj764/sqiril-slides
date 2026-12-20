// Does a real presentation program open what the app writes? Builds a deck, makes every kind of edit the screen and the Copilot make, has LibreOffice turn it
// into a PDF, and reads the PDF back: how many pages, the text on each, the pictures, the page size. Not part of `npm test` (it needs LibreOffice: soffice,
// and pdftotext, pdfimages and pdfinfo from poppler):   npm run compat
import { execFileSync } from 'node:child_process';
import fs from 'node:fs'; import os from 'node:os'; import path from 'node:path';
import { edit } from '../src/office/slideedit.js';
import { model } from '../src/office/pptx.js';
import { makeDeck, PNG } from '../test/fixture.mjs';
import { newDeck } from '../src/office/template.js';

const start = makeDeck();
const edits = [
  { op: 'set', slide: 1, shape: 2, text: 'Annual plan 2027' },
  { op: 'format', slide: 1, shape: 3, find: 'grew', set: { i: true, sz: 30, c: '#cc0000', ff: 'Georgia' } },
  { op: 'paragraph', slide: 2, shape: 3, paragraph: 1, set: { bullet: 'number' } },
  { op: 'paragraph', slide: 2, shape: 3, paragraph: 2, set: { bullet: 'number' } },
  { op: 'move', slide: 2, shape: 4, x: 420, y: 300, w: 240, h: 90 },
  { op: 'style', slide: 2, shape: 4, fill: '#00aa55', line: '#003300' },
  { op: 'addtext', slide: 2, text: 'Added by the Copilot', x: 40, y: 430, w: 400, h: 50, size: 24, bold: true, color: '#336699' },
  { op: 'addshape', slide: 2, geom: 'ellipse', x: 560, y: 60, w: 100, h: 100, fill: '#ff8800' },
  { op: 'addpicture', slide: 1, bytes: PNG, x: 560, y: 380, w: 100, alt: 'A small picture' },
  { op: 'cell', slide: 3, shape: 4, row: 2, col: 2, text: '999' },
  { op: 'notes', slide: 1, text: 'Open with the numbers.' },
  { op: 'addslide', after: 1, layout: 'Title and Content', title: 'Agenda', body: 'First item\nSecond item' },
  { op: 'duplicate', slide: 3 },
];
// slide numbers in one call mean the deck as it was before the call, so the moves and the removal are a second call on the result
const first = edit(start, edits);
if (!first.buf || first.done.length !== edits.length) { console.log('FAIL the edits did not all apply:', first.done.length, 'of', edits.length, (first.notes || []).join(' ')); process.exit(1); }
const r = edit(first.buf, [{ op: 'moveslide', slide: 4, to: 3 }, { op: 'deleteslide', slide: 5 }]);
if (!r.buf || r.done.length !== 2) { console.log('FAIL the move and removal did not apply:', (r.notes || []).join(' ')); process.exit(1); }
const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'slides-compat-')), file = path.join(dir, 'deck.pptx'); fs.writeFileSync(file, r.buf);
const run = (cmd, args) => execFileSync(cmd, args, { encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'], timeout: 120000 });
run('soffice', ['--headless', `-env:UserInstallation=file://${dir}/profile`, '--convert-to', 'pdf', '--outdir', dir, file]);
const pdf = path.join(dir, 'deck.pdf'), text = run('pdftotext', ['-layout', pdf, '-']), pages = text.split('\f').filter((p, i, a) => i < a.length - 1 || p.trim());
const images = run('pdfimages', ['-list', pdf]).split('\n').filter((l) => /^\s*\d+\s+\d+\s+image/.test(l)), info = /Page size:\s+([\d.]+) x ([\d.]+) pts/.exec(run('pdfinfo', [pdf]));
const m = model(r.buf);
const checks = [
  ['LibreOffice opened the file and made a PDF', fs.existsSync(pdf)],
  ['it has the four slides we left in the deck', pages.length === 4 && m.slides.length === 4, `${pages.length} pages, ${m.slides.length} slides in the model`],
  ['slide 1 has the new title and its subtitle', /Annual plan 2027/.test(pages[0] || '') && /Revenue grew in March/.test(pages[0] || '')],
  ['the new slide came in second, with its title and two items', /Agenda/.test(pages[1] || '') && /First item/.test(pages[1] || '') && /Second item/.test(pages[1] || '')],
  ['the numbered list and the added text box are drawn', /1\.\s+Grow the team/.test(pages.join('\f')) && /2\.\s+Ship the app/.test(pages.join('\f')) && /Added by the Copilot/.test(pages.join('\f'))],
  ['the moved slide is third and the table cell we changed is on it', /Numbers/.test(pages[2] || '') && /999/.test(pages[2] || '') && /Goals/.test(pages[3] || '')],
  ['the picture we added is in the PDF', images.length >= 2, `${images.length} images`],
  ['the page keeps the deck\'s size (720 x 540 points)', !!info && Math.abs(Number(info[1]) - 720) < 2 && Math.abs(Number(info[2]) - 540) < 2, info ? `${info[1]} x ${info[2]}` : 'no size'],
  ['the speaker notes were written to the file', m.slides[0].notes === 'Open with the numbers.'],
];
let failed = 0; for (const [name, ok, extra] of checks) { console.log(ok ? 'PASS' : 'FAIL', name, ok ? '' : extra || ''); if (!ok) failed++; }

// a deck made from the built-in template: every layout used, in the dark palette and at 4:3 and 16:9
for (const [palette, ratio, w] of [['dark', '16:9', 960], ['green', '4:3', 720]]) {
  const t = edit(newDeck({ palette, ratio, font: 'Georgia', title: 'Template deck', subtitle: 'Made by the Copilot' }), ['Title and Content', 'Section Header', 'Two Content', 'Title Only', 'Blank'].map((layout, i) => ({ op: 'addslide', layout, title: `Slide ${i + 2} ${layout}`, body: 'First point\nSecond point' })));
  if (!t.buf) { console.log('FAIL the template deck edits made nothing:', t.notes.join(' ')); failed++; continue; }
  const f3 = path.join(dir, `tpl-${palette}.pptx`); fs.writeFileSync(f3, t.buf); run('soffice', ['--headless', `-env:UserInstallation=file://${dir}/profile`, '--convert-to', 'pdf', '--outdir', dir, f3]);
  const txt = run('pdftotext', ['-layout', path.join(dir, `tpl-${palette}.pdf`), '-']), pg = txt.split('\f').filter((p, i, a) => i < a.length - 1 || p.trim()), size = /Page size:\s+([\d.]+) x ([\d.]+) pts/.exec(run('pdfinfo', [path.join(dir, `tpl-${palette}.pdf`)]));
  const good = pg.length === 6 && /Template deck/.test(pg[0]) && /Made by the Copilot/.test(pg[0]) && /Slide 2 Title and Content/.test(pg[1]) && /First point/.test(pg[1]) && /Slide 3 Section Header/.test(pg[2]) && /Slide 5 Title Only/.test(pg[4]) && !/First point/.test(pg[4]) && size && Math.abs(Number(size[1]) - w) < 2;
  console.log(good ? 'PASS' : 'FAIL', `a new ${ratio} ${palette} deck with every layout is drawn: ${pg.length} pages, ${size ? size[1] + ' x ' + size[2] : 'no size'}`); if (!good) { failed++; console.log(txt.slice(0, 900)); }
}
if (failed) console.log('\n' + text.slice(0, 1800));
fs.rmSync(dir, { recursive: true, force: true }); process.exit(failed ? 1 : 0);
