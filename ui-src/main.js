// The Slides screen: a PowerPoint deck in Sqiril's window, plus the list of the Copilot's changes. It runs in a sandboxed frame and talks to this app's tools
// only, through src/sdk/screen.js. It never writes a file itself: what you do goes to slides_save_edits, the Copilot's changes to slides_apply.
import { connect } from '../src/sdk/screen.js';
import { ago, cleanName, dirOf, folders as foldersOf, select as pickFiles, sizeLabel } from './explorer.js';
import { buildBar, stepSize, uniform } from './bar.js';
import { PX, slideEl } from './draw.js';

const $ = (id) => document.getElementById(id);
const el = (tag, props = {}, ...kids) => { const e = Object.assign(document.createElement(tag), props); for (const k of kids) e.append(k); return e; };
const POLL_MS = 2000, SAVE_MS = 900, THUMB_PX = 150;

const state = { sqiril: null, file: null, deck: null, n: 1, sel: null, k: 1, turns: [], lastTurns: -1, sideOpen: false, notesOpen: true, mtime: 0, dirty: new Map(), notesDirty: null, busy: false, saving: false, pendingSelect: null };
let saveTimer, bar = null;

const say = (text, bad = false) => { const s = $('status'); s.textContent = text; s.className = bad ? 'status bad' : 'status'; };
const call = (tool, args) => state.sqiril.call(tool, args);
const callJson = (tool, args) => state.sqiril.callJson(tool, args);
const short = (s, n = 60) => { s = String(s ?? '').replace(/\s+/g, ' ').trim(); return s.length > n ? `${s.slice(0, n - 1)}…` : s; };

// ---- the file list: a small explorer (search, folders, sort) over what the app was given -----------------------------------------------------
const ICON = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="4" width="18" height="12" rx="1.5"/><path d="M8 20h8M12 16v4"/></svg>';
const ex = { files: [], more: false, q: '', dir: '', sort: 'recent' };

function paintList() {
  const box = $('files'), shown = pickFiles(ex.files, ex), groups = foldersOf(ex.files);
  $('tools').hidden = !ex.files.length;
  $('count').textContent = ex.files.length ? `${shown.length === ex.files.length ? shown.length : `${shown.length} of ${ex.files.length}`} file${ex.files.length === 1 ? '' : 's'}${ex.more ? ' (the newest)' : ''}` : '';
  $('folders').replaceChildren(...(groups.length > 1 ? [{ dir: '', label: 'All', count: ex.files.length }, ...groups] : []).map((g, gi) => {
    const chip = el('button', { type: 'button', className: 'chip' }, g.label, el('i', { textContent: String(g.count) })); chip.dataset.testid = `slides-folder-${gi}`;
    chip.title = g.dir || 'Every folder'; chip.setAttribute('aria-pressed', String(ex.dir === g.dir)); chip.onclick = () => { ex.dir = g.dir; paintList(); }; return chip;
  }));
  if (!ex.files.length) { box.replaceChildren(el('p', { className: 'muted empty', textContent: 'No PowerPoint files (.pptx) in the folders you chose for this app. Add a folder on the Apps page.' })); return; }
  if (!shown.length) { box.replaceChildren(el('p', { className: 'muted empty', textContent: ex.q.trim() ? `No presentation matches "${ex.q.trim()}".` : 'No presentation in this folder.' })); return; }
  box.replaceChildren(...shown.map((f, fi) => {
    const b = el('button', { type: 'button', className: 'file' }), ico = el('span', { className: 'ico' }); ico.innerHTML = ICON;
    b.append(ico, el('span', { className: 'txt' }, el('b', { textContent: cleanName(f) }), el('span', { className: 'muted', textContent: `${foldersOf([f])[0].label} · ${ago(f.modified)} · ${sizeLabel(f.size)}` })));
    b.title = f.path; b.dataset.testid = `slides-file-${fi}`; b.onclick = () => openFile(f.path, cleanName(f)); return b;
  }));
}

async function showList() {
  state.sqiril?.setFile?.(null); // the window's address goes back to the file list
  state.file = null; state.deck = null; state.sel = null; stopWatching();
  $('deck').hidden = true; $('side').hidden = true; $('changesBtn').hidden = true; $('notesBtn').hidden = true; $('tools2').hidden = true; $('picker').hidden = false; $('title').textContent = 'Slides'; $('count2').textContent = ''; say(''); $('back').hidden = true; $('cut').hidden = true;
  $('files').replaceChildren(el('p', { className: 'muted empty', textContent: 'Looking for PowerPoint files…' }));
  try { const { files, more } = await callJson('slides_list', {}); ex.files = files; ex.more = more; if (ex.dir && !files.some((f) => dirOf(f.path) === ex.dir)) ex.dir = ''; paintList(); $('search').focus(); }
  catch (e) { $('files').replaceChildren(el('p', { className: 'bad empty', textContent: String(e.message || e) })); }
}

/** A new empty deck, in the folder that is chosen in the list (or the app's first folder), opened straight away. */
async function newPresentation() {
  const btn = $('newDeck'); btn.disabled = true; say('Making a presentation…');
  try {
    let out = '', sep = ex.dir.includes('\\') ? '\\' : '/';
    if (!ex.dir) out = await call('slides_create', {});
    else for (let n = 1; ; n++) { try { out = await call('slides_create', { path: `${ex.dir}${sep}${n === 1 ? 'New presentation' : `New presentation (${n})`}.pptx` }); break; } catch (e) { if (!/already exists/.test(String(e.message || e)) || n > 50) throw e; } }
    const made = /^Made (.+?\.pptx):/.exec(out)?.[1]; if (!made) throw new Error('The presentation was made, but its name was not understood.');
    await openFile(made, made.split(/[\\/]/).pop());
  } catch (e) { say(String(e.message || e), true); } finally { btn.disabled = false; }
}

// ---- pictures: fetched one at a time and kept while the file is open ---------------------------------------------------------------------------
const pics = new Map();
function loadPic(part) {
  const key = `${state.file?.path}|${part}`;
  if (!pics.has(key)) { if (pics.size > 60) pics.delete(pics.keys().next().value); pics.set(key, callJson('slides_media', { path: state.file.path, part }).then((m) => (m.data ? `data:${m.mime};base64,${m.data}` : null), () => null)); }
  return pics.get(key);
}

// ---- what the Copilot changed, as marks on the slides ------------------------------------------------------------------------------------------
const markedIds = (n) => new Set(state.turns.flatMap((t) => t.changes.filter((c) => c.slide === n && c.shape && c.kind !== 'removed').map((c) => c.shape)));
const changedSlides = () => new Set(state.turns.flatMap((t) => t.changes.map((c) => c.slide)));

// ---- drawing the strip and the slide ------------------------------------------------------------------------------------------------------------
const slideAt = (n) => state.deck?.slides[n - 1];
const shapeModel = (id) => slideAt(state.n)?.shapes.find((s) => s.id === id);
const shapeNode = (id) => $('stage').querySelector(`.sh[data-id="${id}"]`);

function renderStrip() {
  const strip = $('strip'), changed = changedSlides(), { w, h } = state.deck.size, zoom = THUMB_PX / (w * PX);
  strip.replaceChildren(...state.deck.slides.map((sl) => {
    const t = el('div', { className: `thumb${sl.n === state.n ? ' cur' : ''}${changed.has(sl.n) ? ' changed' : ''}` }); t.dataset.n = String(sl.n); t.dataset.testid = `slides-slide-${sl.n}`; t.draggable = true; t.title = `Slide ${sl.n}`;
    const frame = el('div', { className: 'frame' }); frame.style.cssText = `width:${THUMB_PX}px;height:${Math.round(h * PX * zoom)}px`;
    const s = slideEl(sl, state.deck.size, { load: loadPic, interactive: false }); s.style.zoom = String(zoom); frame.append(s);
    t.append(el('span', { className: 'n', textContent: String(sl.n) }), frame); return t;
  }));
  strip.querySelector('.thumb.cur')?.scrollIntoView({ block: 'nearest' });
}
function markStrip() { for (const t of $('strip').children) t.classList.toggle('cur', Number(t.dataset.n) === state.n); $('strip').querySelector('.thumb.cur')?.scrollIntoView({ block: 'nearest' }); }

function fit() {
  if (!state.deck) return;
  const wrap = $('stageWrap'), { w, h } = state.deck.size, k = Math.max(0.1, Math.min((wrap.clientWidth - 32) / (w * PX), (wrap.clientHeight - 32) / (h * PX)));
  state.k = k; const st = $('stage'); st.style.width = `${Math.round(w * PX * k)}px`; st.style.height = `${Math.round(h * PX * k)}px`; if (st.firstChild) st.firstChild.style.zoom = String(k);
}
function renderStage() {
  const st = $('stage'), sl = slideAt(state.n); st.replaceChildren();
  if (!sl) return;
  const d = slideEl(sl, state.deck.size, { load: loadPic, marked: markedIds(state.n), interactive: true });
  for (const s of sl.shapes) if (s.ph && !s.text && s.paras) { const n = d.querySelector(`.sh[data-id="${s.id}"]`); if (n) n.dataset.empty = '1'; }
  st.append(d); fit(); if (state.sel !== null && shapeModel(state.sel)) select(state.sel); else { state.sel = null; showSel(); }
}
function renderNotes() { const sl = slideAt(state.n); const t = $('notes'); if (document.activeElement !== t || state.notesDirty === null) t.value = sl?.notes ?? ''; $('notesBox').hidden = !state.notesOpen; $('notesBtn').setAttribute('aria-pressed', String(state.notesOpen)); }
function renderAll() {
  const n = state.deck.slides.length; $('count2').textContent = `${n} slide${n === 1 ? '' : 's'}`;
  renderStrip(); renderStage(); renderNotes(); renderChanges(); updateBar(); refreshHistory();
  $('cut').textContent = state.deck.cut ? 'This deck is long: only its first slides are shown here.' : ''; $('cut').hidden = !state.deck.cut;
}

// ---- loading, saving and noticing the Copilot -----------------------------------------------------------------------------------------------
async function loadFile(path) {
  const load = await callJson('slides_load', { path }), { turns } = await callJson('slides_changes', { path });
  state.deck = load; state.file = { path: load.path, name: load.name }; state.mtime = load.mtimeMs; state.turns = turns; state.dirty.clear(); state.notesDirty = null;
  state.n = Math.min(Math.max(1, state.n), Math.max(1, load.slides.length)); renderAll();
}
async function openFile(path, shownName) {
  state.sqiril?.setFile?.(path); // the window's address follows the file, so a reload comes back to it
  $('picker').hidden = true; $('deck').hidden = false; $('tools2').hidden = false; say('Opening…'); $('back').hidden = false; $('notesBtn').hidden = false; state.n = 1; state.sel = null; state.lastTurns = -1; state.sideOpen = false; pics.clear();
  try { await loadFile(path); $('title').textContent = shownName || state.file.name; say('Saved'); startWatching(); }
  catch (e) { say(String(e.message || e), true); showList(); }
}

const hasPending = () => state.dirty.size > 0 || state.notesDirty !== null;
/** Save what is waiting, plus `extra`. With reload, the deck is read again afterwards (needed after anything that changes the structure). */
async function send(extra = [], { reload = false } = {}) {
  const edits = [...state.dirty.values(), ...extra, ...(state.notesDirty ? [{ op: 'notes', slide: state.notesDirty.slide, text: state.notesDirty.text }] : [])];
  if (!edits.length) return true;
  state.saving = true; say('Saving…'); const sent = new Map(state.dirty), sentNotes = state.notesDirty;
  try {
    const v = await callJson('slides_version', { path: state.file.path });
    if (v.mtimeMs !== state.mtime) { state.dirty.clear(); state.notesDirty = null; say('The deck changed under you: showing it as it is now.', true); await loadFile(state.file.path); return false; }
    let refused = '';
    for (let i = 0; i < edits.length; i += 300) { const out = await call('slides_save_edits', { path: state.file.path, edits: edits.slice(i, i + 300) }); if (typeof out === 'string' && /Nothing was changed|Not done:/.test(out)) refused = out.replace(/ This is change \d+.*$/s, ''); }
    for (const [k, d] of sent) { if (state.dirty.get(k) === d) state.dirty.delete(k); const s = slideAt(d.slide)?.shapes.find((x) => x.id === d.shape); if (s && d.op === 'set') s.text = d.text; }
    if (state.notesDirty === sentNotes) state.notesDirty = null; if (sentNotes && slideAt(sentNotes.slide)) slideAt(sentNotes.slide).notes = sentNotes.text;
    state.mtime = (await callJson('slides_version', { path: state.file.path })).mtimeMs; say('Saved');
    if (reload) await loadFile(state.file.path); else refreshHistory();
    if (refused) say(short(refused.replace(/^Nothing was changed\.\s*/, ''), 160) || 'That was not changed.', true);
    return true;
  } catch (e) { say(`Not saved: ${String(e.message || e)}`, true); return false; }
  finally { state.saving = false; if (hasPending()) { clearTimeout(saveTimer); saveTimer = setTimeout(save, 3000); } }
}
const save = () => (state.saving || !state.file || !hasPending() ? undefined : send());
const later = () => { say('Editing…'); clearTimeout(saveTimer); saveTimer = setTimeout(save, SAVE_MS); };

let poll;
const stopWatching = () => { clearInterval(poll); poll = null; };
function startWatching() {
  stopWatching();
  poll = setInterval(async () => {
    if (document.hidden || !state.file || state.saving || hasPending() || state.busy) return;
    try {
      const v = await callJson('slides_version', { path: state.file.path });
      if (v.mtimeMs === state.mtime) return;
      state.busy = true; say('The Copilot changed this file…'); await loadFile(state.file.path); say('Updated');
    } catch (e) { say(String(e.message || e), true); } finally { state.busy = false; }
  }, POLL_MS);
}
async function refreshHistory() { if (!state.file) return; try { bar?.history(await callJson('slides_history', { path: state.file.path })); } catch { /* the buttons stay as they were */ } }
async function step(tool) {
  if (state.busy || state.saving || !state.file) return;
  clearTimeout(saveTimer);
  try { if (hasPending() && !(await send())) return; state.busy = true; await call(tool, { path: state.file.path }); await loadFile(state.file.path); say(tool === 'slides_step_back' ? 'Undone' : 'Redone'); }
  catch (e) { say(String(e.message || e), true); refreshHistory(); } finally { state.busy = false; }
}

// ---- where the caret and the selection are ----------------------------------------------------------------------------------------------------
/** The text of a paragraph element as the file has it: a line break is \v. */
function textOfP(p) { let out = ''; const walk = (n) => { for (const c of n.childNodes) { if (c.nodeType === 3) out += c.data; else if (c.nodeName === 'BR') out += '\u000b'; else walk(c); } }; walk(p); return out; }
function offsetIn(p, node, off) { let n = 0, found = false; const walk = (x) => { for (const c of x.childNodes) { if (found) return; if (c === node) { found = true; if (c.nodeType === 3) n += off; else for (let i = 0; i < off; i++) n += textOfP({ childNodes: [c.childNodes[i]].filter(Boolean) }).length; return; } if (c.nodeType === 3) n += c.data.length; else if (c.nodeName === 'BR') n += 1; else { walk(c); if (found) return; } } }; if (node === p) { for (let i = 0; i < off; i++) n += textOfP({ childNodes: [p.childNodes[i]].filter(Boolean) }).length; return n; } walk(p); return n; }
function placeCaret(p, from, to = from) {
  p.focus({ preventScroll: true }); const r = document.createRange(); let left = from, set = false; const spot = (target, setter) => { let n = target; const walk = (x) => { for (const c of x.childNodes) { if (c.nodeType === 3) { if (n <= c.data.length) { setter(c, n); return true; } n -= c.data.length; } else if (c.nodeName === 'BR') { if (n === 0) { setter(x, [...x.childNodes].indexOf(c)); return true; } n -= 1; } else if (walk(c)) return true; } return false; }; if (!walk(p)) setter(p, p.childNodes.length); };
  spot(left, (nd, o) => r.setStart(nd, o)); spot(to, (nd, o) => r.setEnd(nd, o)); void set; const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r);
}
/** What the bar acts on: { id, p, from, to } for a caret or selection in a paragraph, { id } for a selected shape, or null. */
function context() {
  const p = document.activeElement?.closest?.('.p'), sh = p?.closest?.('.sh');
  if (p && sh && $('stage').contains(p)) { const sel = getSelection(); let from = 0, to = 0; if (sel.rangeCount && p.contains(sel.anchorNode)) { const r = sel.getRangeAt(0); from = offsetIn(p, r.startContainer, r.startOffset); to = offsetIn(p, r.endContainer, r.endOffset); } return { id: Number(sh.dataset.id), p: Number(p.dataset.p), from, to }; }
  return state.sel !== null ? { id: state.sel } : null;
}
function restore(c) { if (!c) return; select(c.id); if (c.p !== undefined) { const p = shapeNode(c.id)?.querySelectorAll('.p')[c.p]; if (p) placeCaret(p, c.from ?? 0, c.to ?? c.from ?? 0); } }

// ---- selecting a shape, and moving and resizing it ------------------------------------------------------------------------------------------
function select(id) {
  state.sel = id;
  for (const p of $('stage').querySelectorAll('.sh .p')) p.removeAttribute('contenteditable');
  const sh = id === null ? null : shapeNode(id); if (sh?.dataset.text) for (const p of sh.querySelectorAll('.p')) p.contentEditable = 'plaintext-only';
  showSel(); updateBar();
}
function showSel() {
  const slide = $('stage').firstChild; slide?.querySelector('.selbox')?.remove();
  if (state.sel === null || !slide) return;
  const s = shapeModel(state.sel); if (!s || s.x === undefined) return;
  // a box of text or a table is clicked into, so only its edges drag it
  const b = el('div', { className: `selbox${s.paras || s.kind === 'table' ? ' text' : ''}` }); b.style.cssText = `left:${s.x}pt;top:${s.y}pt;width:${s.w}pt;height:${s.h}pt;${s.rot ? `transform:rotate(${s.rot}deg)` : ''}`;
  b.append(el('div', { className: 'mover' }), ...['t', 'b', 'l', 'r'].map((e) => el('div', { className: `edge ${e}` })), ...['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'].map((d) => el('div', { className: `hd ${d}` })));
  if (s.kind === 'group' || s.kind === 'other') b.querySelectorAll('.hd').forEach((h) => h.remove());
  slide.append(b);
}
function drag(e, mode, dir) {
  const s = shapeModel(state.sel), node = shapeNode(state.sel), box = $('stage').querySelector('.selbox'); if (!s || !node || !box || s.x === undefined) return;
  e.preventDefault(); const start = { x: e.clientX, y: e.clientY }, o = { x: s.x, y: s.y, w: s.w, h: s.h }, per = state.k * PX; let now = { ...o }, moved = false; const cap = e.target; try { cap.setPointerCapture(e.pointerId); } catch { /* fine */ }
  const paint = () => { for (const t of [node, box]) t.style.cssText = t.style.cssText.replace(/(left|top|width|height):[^;]+;?/g, ''); for (const t of [node, box]) t.style.cssText += `;left:${now.x}pt;top:${now.y}pt;width:${now.w}pt;height:${now.h}pt`; };
  const onMove = (ev) => {
    const dx = (ev.clientX - start.x) / per, dy = (ev.clientY - start.y) / per; if (Math.abs(dx) + Math.abs(dy) > 0.4) moved = true; now = { ...o };
    if (mode === 'move') { now.x = o.x + dx; now.y = o.y + dy; } else {
      if (dir.includes('e')) now.w = Math.max(6, o.w + dx); if (dir.includes('s')) now.h = Math.max(6, o.h + dy);
      if (dir.includes('w')) { now.w = Math.max(6, o.w - dx); now.x = o.x + (o.w - now.w); } if (dir.includes('n')) { now.h = Math.max(6, o.h - dy); now.y = o.y + (o.h - now.h); }
    }
    paint();
  };
  const onUp = async () => {
    cap.removeEventListener('pointermove', onMove); cap.removeEventListener('pointerup', onUp); cap.removeEventListener('pointercancel', onUp);
    if (!moved) return; const r = (v) => Math.round(v * 10) / 10;
    await commit([{ op: 'move', slide: state.n, shape: s.id, x: r(now.x), y: r(now.y), w: r(now.w), h: r(now.h) }]);
  };
  cap.addEventListener('pointermove', onMove); cap.addEventListener('pointerup', onUp); cap.addEventListener('pointercancel', onUp);
}

/** Save what is waiting and `ops`, read the deck again, and put the selection and caret back where they were. */
async function commit(ops, { select: want } = {}) {
  if (state.busy || state.saving) return false; const snap = context(); state.busy = true;
  try { clearTimeout(saveTimer); const ok = await send(ops, { reload: true }); if (!ok) return false; if (want) want(); else restore(snap); return true; } finally { state.busy = false; }
}

// ---- typing in a shape -------------------------------------------------------------------------------------------------------------------------
function onInput(e) {
  const td = e.target.closest?.('td'), p = e.target.closest?.('.p'), sh = e.target.closest?.('.sh'); if (!sh) return;
  const id = Number(sh.dataset.id);
  if (td) { state.dirty.set(`c${id}:${td.dataset.r}:${td.dataset.c}`, { op: 'cell', slide: state.n, shape: id, row: Number(td.dataset.r), col: Number(td.dataset.c), text: td.innerText.replace(/\n$/, '') }); later(); return; }
  if (!p) return;
  const lines = [...sh.querySelectorAll('.p')].map(textOfP); state.dirty.set(`s${id}`, { op: 'set', slide: state.n, shape: id, text: lines.join('\n') }); if (sh.dataset.empty) { if (lines.join('')) delete sh.dataset.empty; } else if (!lines.join('') && shapeModel(id)?.ph) sh.dataset.empty = '1'; later();
}
async function onKey(e) {
  const p = e.target.closest?.('.p'), sh = p?.closest('.sh'); if (!p || !sh || e.isComposing || state.saving || state.busy) return;
  const id = Number(sh.dataset.id), idx = Number(p.dataset.p), all = [...sh.querySelectorAll('.p')], c = context();
  if (e.key === 'Enter' && !e.ctrlKey && !e.metaKey) {
    e.preventDefault(); const text = textOfP(p), from = c?.from ?? text.length, to = c?.to ?? from, lines = all.map(textOfP); lines.splice(idx, 1, text.slice(0, from), text.slice(to)); state.dirty.delete(`s${id}`);
    await commit([{ op: 'set', slide: state.n, shape: id, text: lines.join('\n') }], { select: () => { select(id); const q = shapeNode(id)?.querySelectorAll('.p')[idx + 1]; if (q) placeCaret(q, 0); } });
  } else if (e.key === 'Backspace' && idx > 0 && c && c.from === 0 && c.to === 0) {
    e.preventDefault(); const lines = all.map(textOfP), join = lines[idx - 1].length; lines.splice(idx - 1, 2, lines[idx - 1] + lines[idx]); state.dirty.delete(`s${id}`);
    await commit([{ op: 'set', slide: state.n, shape: id, text: lines.join('\n') }], { select: () => { select(id); const q = shapeNode(id)?.querySelectorAll('.p')[idx - 1]; if (q) placeCaret(q, join); } });
  }
}

// ---- the bar: what the person asked for, turned into edits ----------------------------------------------------------------------------------
const runsOf = (c) => {
  const s = c && shapeModel(c.id); if (!s?.paras) return []; const ps = c.p !== undefined ? [s.paras[c.p]] : s.paras, out = [];
  for (const p of ps.filter(Boolean)) { let at = 0; for (const r of p.runs) { const end = at + r.text.length; if (c.p === undefined || c.to === c.from || (end > c.from && at < c.to)) out.push(r.f); at = end; } if (!p.runs.length) out.push({}); }
  return out;
};
function updateBar() {
  if (!bar) return; const c = context(), s = c && shapeModel(c.id), st = { canShape: !!s && ['shape', 'line'].includes(s.kind), canText: !!s?.paras };
  if (s?.paras) { const runs = runsOf(c), ps = c.p !== undefined ? [s.paras[c.p]].filter(Boolean) : s.paras; for (const k of ['b', 'i', 'u']) st[k] = uniform(runs.map((f) => !!f[k])); st.ff = uniform(runs.map((f) => f.ff)); st.sz = uniform(runs.map((f) => f.sz)); st.c = uniform(runs.map((f) => f.c)); st.al = uniform(ps.map((p) => ({ ctr: 'center', r: 'right', just: 'left' }[p.al] || 'left'))); const l = uniform(ps.map((p) => (p.bu === 'num' ? 'number' : p.bu ? 'bullet' : 'none'))); if (l && l !== 'none') st.list = l; }
  st.canTable = s?.kind === 'table'; st.tableCell = !!document.activeElement?.closest?.('td');
  if (s) { st.fillc = s.fill && s.fill !== 'none' ? s.fill : undefined; st.linec = s.line && s.line.c !== 'none' ? s.line.c : undefined; }
  bar.update(st);
}
const none = () => say('Select a shape or some text first.', true);
async function format(set) { const c = context(); if (!c) return none(); const op = { op: 'format', slide: state.n, shape: c.id, set }; if (c.p !== undefined) { op.paragraph = c.p + 1; if (c.to > c.from) { op.from = c.from; op.to = c.to; } } await commit([op]); }
function toggle(key) { const c = context(); if (!c) return none(); const cur = uniform(runsOf(c).map((f) => !!f[key])); return format({ [key]: !cur }); }
function size(dir) { const c = context(); if (!c) return none(); return format({ sz: stepSize(uniform(runsOf(c).map((f) => f.sz)), dir) }); }
function paraOps(c, fn) { const s = shapeModel(c.id); if (!s?.paras) return []; const idx = c.p !== undefined ? [c.p] : s.paras.map((_, i) => i); return idx.map((i) => fn(s.paras[i], i)).filter(Boolean).map((set) => ({ op: 'paragraph', slide: state.n, shape: c.id, paragraph: set.i + 1, set: set.set })); }
async function para(set) { const c = context(); if (!c) return none(); await commit(paraOps(c, (p, i) => ({ i, set }))); }
async function list(type) { const c = context(); if (!c) return none(); await commit(paraOps(c, (p, i) => ({ i, set: { bullet: (type === 'number' ? p.bu === 'num' : p.bu && p.bu !== 'num') ? 'none' : type } }))); }
async function indent(dir) { const c = context(); if (!c) return none(); await commit(paraOps(c, (p, i) => { const lvl = Math.min(8, Math.max(0, (p.lvl || 0) + dir)); return lvl === (p.lvl || 0) ? null : { i, set: { lvl } }; })); }
async function styleShape(set) { const c = context(); if (!c) return none(); await commit([{ op: 'style', slide: state.n, shape: c.id, ...set }]); }
async function table(action) {
  const s = state.sel !== null ? shapeModel(state.sel) : null; if (!s || s.kind !== 'table') return none();
  const td = document.activeElement?.closest?.('td'), r = td ? Number(td.dataset.r) : undefined, c = td ? Number(td.dataset.c) : undefined, base = { slide: state.n, shape: s.id };
  const op = { rowAbove: { op: 'addrow', after: (r ?? 1) - 1 }, rowBelow: { op: 'addrow', ...(r ? { after: r } : {}) }, colLeft: { op: 'addcol', after: (c ?? 1) - 1 }, colRight: { op: 'addcol', ...(c ? { after: c } : {}) }, delRow: { op: 'deleterow', row: r }, delCol: { op: 'deletecol', col: c } }[action];
  if ((action === 'delRow' && !r) || (action === 'delCol' && !c)) { say('Click in a cell first.', true); return; }
  await commit([{ ...base, ...op }], { select: () => select(s.id) });
}
const newest = () => { const ids = slideAt(state.n)?.shapes.map((s) => s.id) || []; return Math.max(0, ...ids); };
async function add(op) {
  const { w, h } = state.deck.size, before = newest();
  await commit([{ slide: state.n, ...op(w, h) }], { select: () => { const id = newest(); if (id > before) { select(id); const p = shapeNode(id)?.querySelector('.p'); if (p) { placeCaret(p, 0, textOfP(p).length); } } } });
}
const addText = () => add((w, h) => ({ op: 'addtext', text: 'Text', x: Math.round(w / 2 - 150), y: Math.round(h / 2 - 20), w: 300, h: 40, size: 24 }));
const addShape = (geom) => add((w, h) => ({ op: 'addshape', geom, x: Math.round(w / 2 - 100), y: Math.round(h / 2 - 60), w: 200, h: geom === 'line' ? 0.5 : 120 }));
async function newSlide(layout) { const at = state.n; state.n = at + 1; state.sel = null; if (!(await commit([{ op: 'addslide', after: at, layout }], { select: () => select(null) }))) state.n = at; }
async function duplicate() { const at = state.n; state.n = at + 1; state.sel = null; if (!(await commit([{ op: 'duplicate', slide: at }], { select: () => select(null) }))) state.n = at; }
async function deleteSlide() { if (state.deck.slides.length <= 1) { say('A deck keeps at least one slide.', true); return; } const at = state.n; state.sel = null; await commit([{ op: 'deleteslide', slide: at }], { select: () => select(null) }); state.n = Math.min(at, state.deck.slides.length); renderStrip(); renderStage(); renderNotes(); }
async function deleteShape() { if (state.sel === null) return none(); const id = state.sel; state.sel = null; await commit([{ op: 'deleteshape', slide: state.n, shape: id }], { select: () => select(null) }); }
async function moveSlide(from, to) { if (from === to) return; state.n = to; await commit([{ op: 'moveslide', slide: from, to }], { select: () => select(null) }); }

function addPicture() { $('pickPicture').value = ''; $('pickPicture').click(); }
async function onPicture(e) {
  const f = e.target.files?.[0]; if (!f) return; if (!/^image\/(png|jpeg|gif)$/.test(f.type)) { say('A picture must be a PNG, JPEG or GIF file.', true); return; }
  try {
    let url = await new Promise((ok, no) => { const r = new FileReader(); r.onload = () => ok(r.result); r.onerror = () => no(new Error('The picture could not be read.')); r.readAsDataURL(f); });
    if (f.size > 1.5 * 1024 * 1024 && f.type !== 'image/gif') { // big photos are brought down to fit
      const im = await new Promise((ok, no) => { const i = new Image(); i.onload = () => ok(i); i.onerror = () => no(new Error('The picture could not be read.')); i.src = url; }), k = Math.min(1, 1600 / Math.max(im.width, im.height));
      const cv = Object.assign(document.createElement('canvas'), { width: Math.round(im.width * k), height: Math.round(im.height * k) }); cv.getContext('2d').drawImage(im, 0, 0, cv.width, cv.height); url = cv.toDataURL(f.type === 'image/png' ? 'image/png' : 'image/jpeg', 0.85);
    }
    const data = url.slice(url.indexOf(',') + 1); if (data.length > 3.4 * 1024 * 1024 * 1.34) { say('That picture is too big: use one under about 3 MB.', true); return; }
    const before = newest(), { w, h } = state.deck.size;
    await commit([{ op: 'addpicture', slide: state.n, data, alt: f.name.replace(/\.[^.]+$/, ''), x: Math.round(w * 0.2), y: Math.round(h * 0.2) }], { select: () => { const id = newest(); if (id > before) select(id); } });
  } catch (err) { say(String(err.message || err), true); }
}

// ---- going to another slide, and the strip -------------------------------------------------------------------------------------------------
async function go(n) {
  if (!state.deck || n < 1 || n > state.deck.slides.length || n === state.n) return;
  if (hasPending()) { clearTimeout(saveTimer); if (!(await send())) return; }
  state.n = n; state.sel = null; renderStage(); renderNotes(); markStrip(); updateBar();
}
function wireStrip() {
  const strip = $('strip'); let from = 0;
  strip.addEventListener('click', (e) => { const t = e.target.closest('.thumb'); if (t) go(Number(t.dataset.n)); });
  strip.addEventListener('dragstart', (e) => { const t = e.target.closest('.thumb'); if (!t) return; from = Number(t.dataset.n); e.dataTransfer.effectAllowed = 'move'; e.dataTransfer.setData('text/plain', String(from)); });
  strip.addEventListener('dragover', (e) => { const t = e.target.closest('.thumb'); if (!t) return; e.preventDefault(); for (const x of strip.children) x.classList.toggle('over', x === t); });
  strip.addEventListener('dragleave', (e) => { if (!strip.contains(e.relatedTarget)) for (const x of strip.children) x.classList.remove('over'); });
  strip.addEventListener('drop', (e) => { const t = e.target.closest('.thumb'); for (const x of strip.children) x.classList.remove('over'); if (!t) return; e.preventDefault(); moveSlide(from, Number(t.dataset.n)); });
  strip.addEventListener('keydown', (e) => { if (e.key === 'ArrowDown' || e.key === 'ArrowRight') { e.preventDefault(); go(state.n + 1); } else if (e.key === 'ArrowUp' || e.key === 'ArrowLeft') { e.preventDefault(); go(state.n - 1); } else if (e.key === 'Delete') { e.preventDefault(); deleteSlide(); } });
}

// ---- the Copilot's changes -------------------------------------------------------------------------------------------------------------------
function syncSide() {
  const n = state.turns.length; $('side').hidden = !(state.file && state.sideOpen);
  const b = $('changesBtn'); b.hidden = !state.file; b.textContent = n ? `Copilot changes · ${n}` : 'Copilot changes'; b.setAttribute('aria-expanded', String(state.sideOpen)); fit();
}
const KIND = { changed: 'Changed', added: 'Added', removed: 'Removed', moved: 'Moved' };
function renderChanges() {
  if (state.turns.length !== state.lastTurns) { state.sideOpen = state.turns.length > 0; state.lastTurns = state.turns.length; }
  syncSide();
  const box = $('changes');
  if (!state.turns.length) { box.replaceChildren(el('p', { className: 'muted', textContent: 'No changes from the Copilot waiting for you. When it changes this deck they appear here, marked on the slides, and you keep or undo each one.' })); return; }
  box.replaceChildren(...state.turns.map((t) => {
    const card = el('section', { className: 'turn' }), n = t.changes.length + t.more;
    card.append(el('h3', { textContent: t.label || 'A change by the Copilot' }), el('p', { className: 'muted', textContent: `${new Date(t.at).toLocaleTimeString()} · ${n} ${n === 1 ? 'change' : 'changes'}` }));
    const ul = el('ul');
    for (const c of t.changes.slice(0, 10)) {
      const li = el('li'); li.title = `Go to slide ${c.slide}`; li.onclick = () => go(c.slide);
      const what = c.what === 'slide' ? 'slide' : c.what === 'notes' ? 'notes' : c.name || c.what || 'shape', head = el('b', { textContent: `${KIND[c.kind] || c.kind} ${what}, slide ${c.slide}` });
      li.append(head);
      if (c.kind === 'changed' && (c.before || c.after) && !c.look) li.append(': ', el('span', { className: 'was', textContent: short(c.before, 50) }), ' → ', el('span', { textContent: short(c.after, 50) }));
      else if (c.kind === 'changed' && c.look) li.append(el('i', { className: 'muted', textContent: ' · formatting changed' }));
      else if (c.kind === 'added' && c.after) li.append(': ', short(c.after, 60)); else if (c.kind === 'removed' && c.before) li.append(': ', el('span', { className: 'was', textContent: short(c.before, 60) }));
      ul.append(li);
    }
    if (t.changes.length > 10 || t.more) ul.append(el('li', { className: 'muted', textContent: `and ${t.changes.length - 10 + t.more} more` }));
    const msg = el('p', { className: 'bad' }); msg.hidden = true;
    const act = async (tool, force) => {
      state.busy = true; msg.hidden = true;
      try { await call(tool, { path: state.file.path, change: t.id, ...(force ? { force: true } : {}) }); await loadFile(state.file.path); say(tool === 'slides_keep' ? 'Kept' : 'Undone'); }
      catch (e) { const text = String(e.message || e); msg.hidden = false; if (/changed after/.test(text)) { msg.textContent = 'You changed the file after this, so undoing it would lose those edits.'; const b = el('button', { type: 'button', textContent: 'Undo anyway' }); b.onclick = () => act('slides_undo', true); msg.append(' ', b); } else msg.textContent = text; }
      finally { state.busy = false; }
    };
    const keep = el('button', { type: 'button', textContent: 'Keep' }), undo = el('button', { type: 'button', className: 'quiet', textContent: 'Undo' }); keep.dataset.testid = 'slides-keep'; undo.dataset.testid = 'slides-undo';
    keep.onclick = () => act('slides_keep'); undo.onclick = () => act('slides_undo'); card.append(ul, el('div', { className: 'row' }, keep, undo), msg); return card;
  }));
}

// ---- start ----------------------------------------------------------------------------------------------------------------------------------------
async function main() {
  try { state.sqiril = await connect(); } catch (e) { document.body.textContent = String(e.message || e); return; }
  document.documentElement.classList.toggle('dark', state.sqiril.dark);
  const built = buildBar({ undo: () => step('slides_step_back'), redo: () => step('slides_step_forward'), format, toggle, size, para, list, indent, table, fill: (c) => styleShape({ fill: c }), line: (c) => styleShape({ line: c }), addText, addShape, addPicture, newSlide, duplicate, deleteSlide, deleteShape }, () => state.deck?.layouts || []);
  bar = built; $('tools2').append(built.bar);
  const stage = $('stage');
  stage.addEventListener('input', onInput); stage.addEventListener('keydown', onKey);
  stage.addEventListener('pointerdown', (e) => {
    const hd = e.target.closest('.hd'), edge = e.target.closest('.edge, .mover');
    if (hd) { drag(e, 'resize', [...hd.classList].find((c) => /^(nw|n|ne|e|se|s|sw|w)$/.test(c))); return; }
    if (edge) { drag(e, 'move'); return; }
    const sh = e.target.closest('.sh:not(.back)');
    if (!sh) { if (state.sel !== null) { document.activeElement?.blur?.(); select(null); } return; }
    const id = Number(sh.dataset.id); if (state.sel !== id) select(id);
    if (!sh.dataset.text && !sh.querySelector('td')) drag(e, 'move');
  });
  stage.addEventListener('focusin', () => updateBar());
  document.addEventListener('selectionchange', () => { if (state.deck) requestAnimationFrame(updateBar); });
  document.addEventListener('keydown', (e) => {
    const inField = /^(INPUT|TEXTAREA|SELECT)$/.test(document.activeElement?.tagName) || document.activeElement?.isContentEditable;
    if (!state.deck || e.isComposing) return;
    const mod = e.ctrlKey || e.metaKey, k = e.key.toLowerCase();
    if (mod && (k === 'z' || k === 'y') && !hasPending() && !(document.activeElement?.closest?.('#notesBox'))) { e.preventDefault(); step(k === 'y' || e.shiftKey ? 'slides_step_forward' : 'slides_step_back'); return; }
    if (mod && inField && document.activeElement?.closest?.('.p') && 'biu'.includes(k) && k.length === 1) { e.preventDefault(); toggle(k); return; }
    if (inField) { if (e.key === 'Escape' && document.activeElement?.closest?.('.p')) { document.activeElement.blur(); } return; }
    if (state.sel !== null && (e.key === 'Delete' || e.key === 'Backspace')) { e.preventDefault(); deleteShape(); }
    else if (state.sel !== null && e.key.startsWith('Arrow') && document.activeElement !== $('strip')) {
      e.preventDefault(); const s = shapeModel(state.sel); if (!s || s.x === undefined) return; const d = e.shiftKey ? 10 : 1, dx = e.key === 'ArrowLeft' ? -d : e.key === 'ArrowRight' ? d : 0, dy = e.key === 'ArrowUp' ? -d : e.key === 'ArrowDown' ? d : 0;
      s.x += dx; s.y += dy; const n = shapeNode(s.id); if (n) { n.style.left = `${s.x}pt`; n.style.top = `${s.y}pt`; } showSel(); clearTimeout(nudge); nudge = setTimeout(() => commit([{ op: 'move', slide: state.n, shape: s.id, x: Math.round(s.x * 10) / 10, y: Math.round(s.y * 10) / 10 }]), 450);
    } else if (e.key === 'Escape' && state.sel !== null) select(null);
  });
  $('notes').addEventListener('input', () => { state.notesDirty = { slide: state.n, text: $('notes').value }; later(); });
  $('pickPicture').addEventListener('change', onPicture);
  $('back').onclick = async () => { clearTimeout(saveTimer); await save(); showList(); };
  $('changesBtn').onclick = () => { state.sideOpen = !state.sideOpen; syncSide(); };
  $('notesBtn').onclick = () => { state.notesOpen = !state.notesOpen; renderNotes(); fit(); };
  wireStrip(); window.addEventListener('resize', fit); if ('ResizeObserver' in window) new ResizeObserver(fit).observe($('stageWrap'));
  $('search').oninput = (e) => { ex.q = e.target.value; paintList(); };
  $('search').onkeydown = (e) => { if (e.key === 'Enter') { const first = pickFiles(ex.files, ex)[0]; if (first) openFile(first.path, cleanName(first)); } else if (e.key === 'Escape' && ex.q) { ex.q = ''; e.target.value = ''; paintList(); } };
  $('sort').onchange = (e) => { ex.sort = e.target.value; paintList(); };
  $('newDeck').onclick = newPresentation;
  window.addEventListener('beforeunload', () => { if (hasPending()) save(); });
  if (new URLSearchParams(location.search).has('test')) window.__slides = { state, save, loadFile, openFile, select, go, context };
  if (state.sqiril.file) { await openFile(state.sqiril.file.path, state.sqiril.file.name); return; }
  showList();
}
let nudge;
main();
