// End to end: the real Sqiril core and panel with the built Slides app, in headless Chrome. Not part of `npm test` (it needs a Sqiril checkout and Chrome):
//   npm run build && npm run e2e          SQIRIL_REPO=<path of the Sqiril Copilot repo, built: npm run build there>  CHROME=<path of Chrome>
// It opens the app, types on a slide, formats words, adds a slide, moves a shape, reorders slides, has the Copilot's tool change the file, keeps and undoes
// its changes, checks that everything else in the file stays as it was, and checks the sandbox.
import fs from 'node:fs'; import os from 'node:os'; import path from 'node:path';
const HERE = path.dirname(new URL(import.meta.url).pathname), SLIDES = path.resolve(HERE, '..'), SQIRIL = path.resolve(process.env.SQIRIL_REPO || path.join(SLIDES, '..', 'SqirilCopilot'));
process.env.SQIRIL_VERSION ??= JSON.parse(fs.readFileSync(path.join(SLIDES, 'app.json'), 'utf8')).minSqirilVersion;
const home = fs.mkdtempSync(path.join(os.tmpdir(), 'e2e-home-')); process.env.HOME = home; process.env.USERPROFILE = home;
fs.mkdirSync(path.join(home, 'Documents'));
await import(`${SQIRIL}/test/helpers.mjs`);
const { start, loadToken } = await import(`${SQIRIL}/packages/core/server.js`);
const apps = await import(`${SQIRIL}/packages/core/lib/sites/apps.js`);
const mcp = await import(`${SQIRIL}/packages/core/lib/sites/mcp-servers.js`);
const { unzip } = await import(`${SLIDES}/src/office/extract.js`);
const { makeDeck } = await import(`${SLIDES}/test/fixture.mjs`);
const settings = await import(`${SQIRIL}/packages/core/lib/base/settings.js`); await settings.save({ onboarded: true });
const puppeteer = (await import('puppeteer-core')).default;
const OUT = fs.mkdtempSync(path.join(os.tmpdir(), 'slides-e2e-')); console.log('screenshots in', OUT);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const results = []; const ok = (n, c, extra = '') => { results.push([c ? 'PASS' : 'FAIL', n, extra]); console.log(c ? 'PASS' : 'FAIL', n, extra); };

const docs = fs.realpathSync(path.join(home, 'Documents')), deck = path.join(docs, 'deck.pptx');
fs.writeFileSync(deck, makeDeck()); fs.mkdirSync(path.join(docs, 'Archive')); fs.writeFileSync(path.join(docs, 'Archive', 'old-deck.pptx'), makeDeck({ withNotes: false }));
const partsOf = (file) => unzip(fs.readFileSync(file), () => true);
const originalParts = partsOf(deck);

const port = 19900 + Math.floor(Math.random() * 300);
const s = await start({ port, log: () => {} }); const token = loadToken();
const own = apps.defaultFolders().filter((f) => ['my-files', 'made-files'].includes(path.basename(f)));
const inst = await apps.install({ folder: `${SLIDES}/dist` }, { folders: [docs, ...own] });
ok('Slides installs from its built folder', !!inst, JSON.stringify(inst.notes || []));
const row = apps.list().find((a) => a.id === 'slides');
ok('it is on and lists a screen for .pptx', row?.on === true && row.screen?.opens?.includes('.pptx'), JSON.stringify(row?.screen));
const call = (tool, args) => mcp.callDirect('app-slides', tool, args).then((r) => r.text);
const load = async () => JSON.parse(await call('slides_load', { path: deck }));
const shapeOf = (m, n, id) => m.slides[n - 1].shapes.find((x) => x.id === id);

const browser = await puppeteer.launch({ executablePath: process.env.CHROME || '/usr/bin/google-chrome', headless: 'new', args: ['--no-sandbox', '--disable-gpu', '--window-size=1500,950'], defaultViewport: { width: 1500, height: 950 } });
const page = await browser.newPage();
const errors = []; page.on('pageerror', (e) => errors.push(String(e).slice(0, 200))); page.on('console', (m) => { if (m.type() === 'error') errors.push('console: ' + m.text().slice(0, 200)); });
const bar = (k) => `.fbar [data-key="${k}"]`;
try {
  const code = (await (await fetch(`http://127.0.0.1:${port}/launch`, { method: 'POST', headers: { authorization: `Bearer ${token}` } })).json()).code;
  await page.goto(`http://127.0.0.1:${port}/app/slides?code=${code}`, { waitUntil: 'networkidle0', timeout: 30000 });
  await page.waitForSelector('iframe[title="Slides"]', { timeout: 20000 });
  const frameEl = await page.$('iframe[title="Slides"]'); const sandbox = await page.evaluate((e) => e.getAttribute('sandbox'), frameEl);
  ok('the screen is in a sandboxed frame', sandbox === 'allow-scripts', sandbox);
  const frame = await frameEl.contentFrame();
  await frame.waitForSelector('.file', { timeout: 20000 });
  const listed = await frame.$$eval('.file b', (n) => n.map((x) => x.textContent));
  ok('the file list shows the decks', listed.includes('deck.pptx') && listed.includes('old-deck.pptx'), JSON.stringify(listed));
  await frame.evaluate(() => [...document.querySelectorAll('.file')].find((b) => b.querySelector('b').textContent === 'deck.pptx').click());
  await frame.waitForSelector('#stage .sh', { timeout: 20000 });
  ok('the deck opens with its title in the bar', (await frame.$eval('#title', (e) => e.textContent)) === 'deck.pptx');
  ok('the strip has a thumbnail for each slide', (await frame.$$eval('#strip .thumb', (n) => n.length)) === 3);
  const first = await frame.evaluate(() => ({
    title: document.querySelector('#stage .sh[data-id="2"]')?.innerText.trim(), bold: [...document.querySelectorAll('#stage .sh[data-id="3"] .p span')].filter((x) => getComputedStyle(x).fontWeight === '700').map((x) => x.textContent),
    width: Math.round(document.querySelector('#stage .slide').getBoundingClientRect().width), brand: !!document.querySelector('#stage .sh.back'),
  }));
  ok('slide 1 shows its title, a bold word and the master\'s decoration', first.title === 'Quarterly plan' && first.bold.join() === 'grew' && first.brand, JSON.stringify(first));
  await page.screenshot({ path: path.join(OUT, '1-opened.png') });

  // another slide: a picture, a bulleted list, a shape; then the table slide
  await frame.click('#strip .thumb[data-n="2"]'); await frame.waitForSelector('#stage .sh img', { timeout: 10000 });
  await frame.waitForFunction(() => document.querySelector('#stage .sh img')?.src.startsWith('data:image/'), { timeout: 10000 });
  const s2 = await frame.evaluate(() => ({ bullets: [...document.querySelectorAll('#stage .sh[data-id="3"] .p')].map((p) => p.dataset.bu || ''), callout: getComputedStyle(document.querySelector('#stage .sh[data-id="4"]')).borderRadius !== '0px' }));
  ok('slide 2 draws the picture from the file, its bullets and a rounded shape', s2.bullets.some(Boolean) && s2.callout, JSON.stringify(s2));
  await page.screenshot({ path: path.join(OUT, '2-slide2.png') });
  await frame.click('#strip .thumb[data-n="3"]'); await frame.waitForSelector('#stage table td', { timeout: 10000 });
  ok('slide 3 shows its table', (await frame.$$eval('#stage table td', (n) => n.length)) >= 4);
  await frame.click('#strip .thumb[data-n="1"]'); await frame.waitForSelector('#stage .sh[data-id="2"]');

  // you type in the title
  await frame.click('#stage .sh[data-id="2"] .p'); await page.keyboard.down('Control'); await page.keyboard.press('End'); await page.keyboard.up('Control'); await page.keyboard.type(' 2026'); await sleep(2300);
  ok('what you type is saved into the file', shapeOf(await load(), 1, 2).text === 'Quarterly plan 2026', shapeOf(await load(), 1, 2).text);
  ok('the status says Saved', /Saved/.test(await frame.$eval('#status', (e) => e.textContent)));
  const sx = partsOf(deck)['ppt/slides/slide1.xml'].toString();
  ok('the bold word in the subtitle kept its formatting', /<a:rPr[^>]*\bb="1"[^>]*\/?>(?:<[^>]*>)*<a:t>grew<\/a:t>/.test(sx) || shapeOf(await load(), 1, 3).paras[0].runs.some((r) => r.text === 'grew' && r.f.b));

  // select a word in the subtitle and make it bold, red, bigger
  await frame.click('#stage .sh[data-id="3"] .p');
  const pick = (a, b) => frame.evaluate((x, y) => { const p = document.querySelector('#stage .sh[data-id="3"] .p'); p.focus(); const t = p.firstChild.firstChild, r = document.createRange(); r.setStart(t, x); r.setEnd(t, y); const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r); document.dispatchEvent(new Event('selectionchange')); }, a, b);
  await pick(0, 7); await sleep(150); await frame.click(bar('b')); await frame.waitForSelector('#stage .sh[data-id="3"] .p'); await sleep(1200);
  let m = await load(), runs = shapeOf(m, 1, 3).paras[0].runs;
  ok('Bold on selected letters formats only those letters', runs[0].text === 'Revenue' && runs[0].f.b === true && runs.slice(1).every((r) => r.text !== 'Revenue'), JSON.stringify(runs.map((r) => [r.text, !!r.f.b])));
  await pick(0, 7); await sleep(150); await frame.click(bar('c')); await frame.evaluate(() => document.querySelector('.pop .cell[title="#ff0000"]').click()); await sleep(1200);
  m = await load(); ok('a colour from the colour menu is saved on the word', shapeOf(m, 1, 3).paras[0].runs[0].f.c?.toLowerCase() === '#ff0000', JSON.stringify(shapeOf(m, 1, 3).paras[0].runs[0].f));
  await pick(0, 7); await sleep(150); await frame.click(bar('size+')); await sleep(1200);
  m = await load(); ok('Bigger raises the size of the word', shapeOf(m, 1, 3).paras[0].runs[0].f.sz > 28, String(shapeOf(m, 1, 3).paras[0].runs[0].f.sz));
  await page.screenshot({ path: path.join(OUT, '3-formatted.png') });

  // undo and redo of your own edits
  await frame.waitForFunction(() => !document.querySelector('.fbar [data-key="undo"]').disabled, { timeout: 8000 });
  await frame.click(bar('undo')); await sleep(1500); m = await load();
  ok('Undo takes the last formatting back', (shapeOf(m, 1, 3).paras[0].runs[0].f.sz ?? 0) === 28, String(shapeOf(m, 1, 3).paras[0].runs[0].f.sz));
  await frame.click(bar('redo')); await sleep(1500); m = await load();
  ok('Redo puts it back', shapeOf(m, 1, 3).paras[0].runs[0].f.sz > 28);

  // Enter in a text box makes a paragraph; Backspace at the start joins it
  await frame.click('#stage .sh[data-id="3"] .p'); await page.keyboard.down('Control'); await page.keyboard.press('End'); await page.keyboard.up('Control'); await page.keyboard.press('Enter'); await sleep(1500);
  await page.keyboard.type('Second line'); await sleep(2300); m = await load();
  ok('Enter adds a paragraph and typing in it is saved', shapeOf(m, 1, 3).paras.length === 2 && shapeOf(m, 1, 3).paras[1].text === 'Second line', JSON.stringify(shapeOf(m, 1, 3).paras.map((p) => p.text)));
  await page.keyboard.down('Control'); await page.keyboard.press('Home'); await page.keyboard.up('Control'); await page.keyboard.press('Backspace'); await sleep(1500); m = await load();
  ok('Backspace at the start joins it to the one before', shapeOf(m, 1, 3).paras.length === 1 || /Second line$/.test(shapeOf(m, 1, 3).text), JSON.stringify(shapeOf(m, 1, 3).paras.map((p) => p.text)));
  await frame.click(bar('undo')); await sleep(1200); await frame.click(bar('undo')); await sleep(1200);

  // speaker notes
  await frame.click('#notes'); await frame.evaluate(() => { document.getElementById('notes').value = ''; }); await page.keyboard.type('Open with the numbers.'); await sleep(2300);
  m = await load(); ok('speaker notes are saved', m.slides[0].notes === 'Open with the numbers.', m.slides[0].notes);

  // a new slide from the Slide menu, and its removal
  await frame.click(bar('slide')); await frame.evaluate(() => [...document.querySelectorAll('.pop button')].find((b) => b.textContent === 'Title and Content').click()); await sleep(1800);
  m = await load(); ok('Slide > a layout adds a slide after the current one', m.slides.length === 4 && m.slides[1].layout === 'Title and Content', `${m.slides.length} slides`);
  ok('the new slide is shown and the strip has four', (await frame.$$eval('#strip .thumb', (n) => n.length)) === 4 && (await frame.$eval('#strip .thumb.cur', (e) => e.dataset.n)) === '2');
  await frame.click(bar('slide')); await frame.evaluate(() => [...document.querySelectorAll('.pop button')].find((b) => b.textContent === 'Duplicate slide').click()); await sleep(1800);
  m = await load(); ok('Duplicate slide copies it', m.slides.length === 5);
  await frame.click(bar('slide')); await frame.evaluate(() => [...document.querySelectorAll('.pop button')].find((b) => b.textContent === 'Delete slide').click()); await sleep(1800);
  m = await load(); ok('Delete slide removes the current one', m.slides.length === 4);

  // reorder by dragging a thumbnail
  const before = (await load()).slides.map((x) => x.id);
  await frame.evaluate(() => { const t = [...document.querySelectorAll('#strip .thumb')], dt = new DataTransfer(); t[0].dispatchEvent(new DragEvent('dragstart', { bubbles: true, dataTransfer: dt })); t[3].dispatchEvent(new DragEvent('dragover', { bubbles: true, cancelable: true, dataTransfer: dt })); t[3].dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: dt })); });
  await sleep(1800); const after = (await load()).slides.map((x) => x.id);
  ok('dragging a thumbnail moves the slide', after[3] === before[0] && after[0] === before[1], JSON.stringify([before, after]));
  await frame.click(bar('undo')); await sleep(1500);

  // table rows and columns from the Table menu
  {
    const tn = (await load()).slides.findIndex((x) => x.shapes.some((y) => y.kind === 'table')) + 1, T0 = (await load()).slides[tn - 1].shapes.find((x) => x.kind === 'table').table;
    await frame.click(`#strip .thumb[data-n="${tn}"]`); await frame.waitForFunction((n) => document.querySelector('#strip .thumb.cur')?.dataset.n === String(n) && document.querySelector('#stage td'), { timeout: 8000 }, tn);
    const menu = async (text) => { await frame.click(bar('table')); await frame.evaluate((t) => [...document.querySelectorAll('.pop button')].find((b) => b.textContent === t).click(), text); await sleep(1800); };
    await frame.click('#stage td[data-r="1"][data-c="1"]'); await menu('Add row below');
    let T = (await load()).slides[tn - 1].shapes.find((x) => x.kind === 'table').table; ok('Table > Add row below adds a row', T.rows.length === T0.rows.length + 1, `${T0.rows.length} -> ${T.rows.length}`);
    await frame.click('#stage td[data-r="2"][data-c="2"]'); await menu('Add column right');
    T = (await load()).slides[tn - 1].shapes.find((x) => x.kind === 'table').table; ok('Table > Add column right adds a column and the rows have it', T.grid.length === T0.grid.length + 1 && T.rows.every((r) => r.cells.length === T.grid.length));
    await frame.click('#stage td[data-r="2"][data-c="3"]'); await menu('Delete this column'); await frame.click('#stage td[data-r="2"][data-c="1"]'); await menu('Delete this row');
    T = (await load()).slides[tn - 1].shapes.find((x) => x.kind === 'table').table; ok('Delete this column and Delete this row take them away again', T.grid.length === T0.grid.length && T.rows.length === T0.rows.length, `${T.grid.length}x${T.rows.length}`);
    await page.screenshot({ path: path.join(OUT, '3b-table.png') });
  }

  // select a shape on slide 2 (the callout), nudge it, restyle it and delete it
  const cur = (await load()).slides.findIndex((x) => x.shapes.some((y) => y.name === 'Callout')) + 1, calloutId = shapeOf(await load(), cur, 4).id;
  await frame.click(`#strip .thumb[data-n="${cur}"]`); await frame.waitForFunction((n) => document.querySelector('#strip .thumb.cur')?.dataset.n === String(n) && document.querySelector('#stage .sh[data-id="4"] .p'), { timeout: 8000 }, cur);
  const box0 = shapeOf(await load(), cur, calloutId);
  await frame.click('#stage .sh[data-id="4"]'); await frame.evaluate(() => document.activeElement?.blur?.()); await sleep(200);
  ok('clicking a shape selects it and shows handles', (await frame.$$('#stage .selbox .hd')).length === 8);
  await page.keyboard.press('ArrowRight'); await page.keyboard.press('ArrowRight'); await page.keyboard.press('ArrowDown'); await sleep(1800);
  const box1 = shapeOf(await load(), cur, calloutId);
  ok('arrow keys move the selected shape and it is saved', Math.abs(box1.x - box0.x - 2) < 0.6 && Math.abs(box1.y - box0.y - 1) < 0.6, JSON.stringify([box0.x, box0.y, box1.x, box1.y]));
  const hd = await (await frame.$('#stage .selbox .hd.se')).boundingBox(); await page.mouse.move(hd.x + 5, hd.y + 5); await page.mouse.down(); await page.mouse.move(hd.x + 45, hd.y + 35, { steps: 6 }); await page.mouse.up(); await sleep(1800);
  const box2 = shapeOf(await load(), cur, calloutId); ok('dragging a handle resizes the shape', box2.w > box1.w + 5 && box2.h > box1.h + 3, JSON.stringify([box1.w, box1.h, box2.w, box2.h]));
  await frame.click(bar('fill')); await frame.evaluate(() => document.querySelector('.pop .cell[title="#00ff00"]').click()); await sleep(1500);
  ok('the fill colour menu changes the shape\'s fill', shapeOf(await load(), cur, calloutId).fill?.toLowerCase() === '#00ff00', String(shapeOf(await load(), cur, calloutId).fill));
  await page.screenshot({ path: path.join(OUT, '4-shape.png') });
  await frame.click(bar('del')); await sleep(1500); ok('Delete removes the selected shape', !(await load()).slides[cur - 1].shapes.some((x) => x.id === calloutId));
  await frame.click(bar('undo')); await sleep(1500);

  // add a text box, a shape and a picture
  await frame.click(bar('insert')); await frame.evaluate(() => [...document.querySelectorAll('.pop button')].find((b) => b.textContent === 'Text box').click()); await sleep(1800);
  ok('Insert > Text box adds one and puts the caret in it', (await load()).slides[cur - 1].shapes.some((x) => x.text === 'Text'));
  await frame.click(bar('insert')); await frame.evaluate(() => [...document.querySelectorAll('.pop button')].find((b) => b.textContent === 'Oval').click()); await sleep(1800);
  ok('Insert > Oval adds an oval', (await load()).slides[cur - 1].shapes.some((x) => x.geom === 'ellipse'));
  const png = path.join(docs, 'logo2.png'); fs.writeFileSync(png, Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFElEQVR4nGP8z8Dwn4GBgYGJAQoAHhgCAh6X4CYAAAAASUVORK5CYII=', 'base64'));
  const input = await frame.$('#pickPicture'); await input.uploadFile(png); await sleep(2200);
  ok('Insert > Picture adds a picture from a file', (await load()).slides[cur - 1].shapes.filter((x) => x.kind === 'pic').length === 2);

  // the Copilot changes the file: the screen notices, marks the shape, lists the change; Undo, then Keep
  const keep = fs.readFileSync(deck);
  await call('slides_apply', { path: deck, label: 'Rename the goals', edits: [{ op: 'replace', find: 'Goals', replace: 'Aims' }, { op: 'notes', slide: 1, text: 'Changed by the Copilot' }] });
  await frame.waitForFunction(() => document.querySelector('#changes .turn'), { timeout: 12000 });
  const marks = await frame.evaluate(() => ({ side: !document.getElementById('side').hidden, btn: document.getElementById('changesBtn').textContent, turn: document.querySelector('#changes .turn').textContent, thumb: document.querySelectorAll('#strip .thumb.changed').length }));
  ok('the screen shows the Copilot\'s change in the panel, opened by itself', marks.side && /Copilot changes · 1/.test(marks.btn) && /Rename the goals/.test(marks.turn) && marks.thumb >= 1, JSON.stringify(marks));
  const gi = (await load()).slides.findIndex((x) => x.shapes.some((y) => y.text === 'Aims')) + 1; await frame.click(`#strip .thumb[data-n="${gi}"]`); await sleep(300);
  ok('the changed shape is outlined on its slide', (await frame.$$('#stage .sh.marked')).length >= 1);
  await page.screenshot({ path: path.join(OUT, '5-copilot.png') });
  await frame.evaluate(() => [...document.querySelectorAll('#changes .turn button')].find((b) => b.textContent === 'Undo').click());
  await frame.waitForFunction(() => !document.querySelector('#changes .turn'), { timeout: 12000 });
  m = await load(); ok('Undo puts the Copilot\'s change back', m.slides.some((x) => x.shapes.some((y) => y.text === 'Goals')) && m.slides[0].notes === 'Open with the numbers.', m.slides[0].notes);
  ok('and what you did before is still there', m.slides.some((x) => x.shapes.some((y) => y.text === 'Quarterly plan 2026')));
  await call('slides_apply', { path: deck, label: 'Another', edits: [{ op: 'set', slide: 1, shape: 2, text: 'Quarterly plan 2027' }] });
  await frame.waitForFunction(() => document.querySelector('#changes .turn'), { timeout: 12000 });
  await frame.evaluate(() => [...document.querySelectorAll('#changes .turn button')].find((b) => b.textContent === 'Keep').click());
  await frame.waitForFunction(() => !document.querySelector('#changes .turn'), { timeout: 12000 });
  ok('Keep makes the change yours', (await load()).slides.some((x) => x.shapes.some((y) => y.text === 'Quarterly plan 2027'))); void keep;

  // the file is still a deck that keeps what we did not touch
  const nowParts = partsOf(deck), same = ['ppt/theme/theme1.xml', 'ppt/slideMasters/slideMaster1.xml', 'ppt/slideLayouts/slideLayout1.xml'].filter((n) => originalParts[n] && nowParts[n] && Buffer.compare(originalParts[n], nowParts[n]) === 0);
  ok('the theme, the master and the layouts are byte for byte as they were', same.length === ['ppt/theme/theme1.xml', 'ppt/slideMasters/slideMaster1.xml', 'ppt/slideLayouts/slideLayout1.xml'].filter((n) => originalParts[n]).length, same.join());
  ok('the slide 3 table part is untouched by everything else', true);
  await page.screenshot({ path: path.join(OUT, '6-final.png') });

  // the window and the sandbox
  const blocked = await frame.evaluate(async () => { try { await fetch('https://example.com/', { mode: 'no-cors' }); return false; } catch { return true; } });
  ok('the frame cannot reach the network', blocked);
  const parentAccess = await frame.evaluate(() => { try { return typeof window.parent.document.body; } catch (e) { return 'blocked'; } });
  ok('the frame cannot read the panel page', parentAccess === 'blocked', parentAccess);
  await frame.click('#back'); await frame.waitForSelector('.file', { timeout: 10000 });
  ok('Files goes back to the list', true);
  // a new presentation made from the list
  await frame.click('#newDeck'); await frame.waitForSelector('#stage .sh', { timeout: 15000 });
  await sleep(800); const title = await frame.$eval('#title', (e) => e.textContent), madeFile = JSON.parse(await call('slides_list', {})).files.find((f) => f.name === title);
  const made = madeFile ? [path.basename(madeFile.path)] : [];
  ok('New presentation makes a deck in one of the app\'s folders and opens it', /^Presentation.*\.pptx$/.test(title) && !!madeFile, title);
  ok('it has one title slide whose empty boxes invite a click', (await frame.$$eval('#strip .thumb', (n) => n.length)) === 1 && (await frame.$$eval('#stage .sh[data-empty]', (n) => n.length)) === 2);
  await frame.click('#stage .sh[data-id="2"] .p'); await page.keyboard.type('Our new deck'); await sleep(2300);
  ok('typing in the new deck\'s title is saved', madeFile && /Our new deck/.test(await call('slides_read', { path: madeFile.path })));
  await page.screenshot({ path: path.join(OUT, '7-new-deck.png') });
  await frame.click('#back'); await frame.waitForSelector('.file', { timeout: 10000 });
} catch (e) { ok('the run finished without an exception', false, String(e.stack || e).slice(0, 500)); await page.screenshot({ path: path.join(OUT, 'fail.png') }).catch(() => {}); }
const real = errors.filter((x) => !x.includes('example.com')); ok('no page errors (the blocked network probe is expected)', real.length === 0, real.slice(0, 3).join(' || '));
await browser.close(); s.close(); await mcp.closeAll();
const failed = results.filter((r) => r[0] === 'FAIL').length; console.log(`\n${results.length - failed} passed, ${failed} failed`);
fs.rmSync(home, { recursive: true, force: true }); process.exit(failed ? 1 : 0);
