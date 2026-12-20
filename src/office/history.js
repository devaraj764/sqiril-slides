// Undo and redo for what the person does in the editor (typing, the formatting bar, insertions): a list of snapshots of the file, one per step, kept
// in the folder "Sqiril undo/docs-history/" next to the SDK's own before-copies. Going back or forward writes the snapshot into the file.
//
// Why snapshots, not a list of reverse edits: the file is the truth, and a snapshot always puts it back exactly, whatever the step was.
// Safety: a step is only undone or redone if the file is still exactly the snapshot the history says it is. If the Copilot (or Word) changed the file
// since, the history is of no use any more and says so; the next edit starts a new one. The Copilot's own changes have their Keep and Undo, apart.
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { changes, rootOf, UNDO_DIR } from '../sdk/index.js';

const STEPS = 40, MAX_BYTES = 120 * 1024 * 1024;
const sha = (buf) => crypto.createHash('sha256').update(buf).digest('hex');
const keyOf = (file) => crypto.createHash('sha1').update(file).digest('hex').slice(0, 16);

function place(file) {
  const root = rootOf(file); if (!root) throw new Error(`${file} is outside the folders you allowed for this app.`);
  return path.join(root, UNDO_DIR, 'slides-history', keyOf(file));
}
const load = (dir) => { try { const h = JSON.parse(fs.readFileSync(path.join(dir, 'index.json'), 'utf8')); return Array.isArray(h.states) && Number.isInteger(h.at) ? h : null; } catch { return null; } };
const save = (dir, h) => { fs.mkdirSync(dir, { recursive: true }); const tmp = path.join(dir, `.index.${crypto.randomBytes(3).toString('hex')}`); fs.writeFileSync(tmp, JSON.stringify(h)); fs.renameSync(tmp, path.join(dir, 'index.json')); };
const drop = (dir, state) => fs.rmSync(path.join(dir, state.name), { force: true });
const snapshot = (dir, h, buf) => { const name = `${h.next++}.snap`; fs.mkdirSync(dir, { recursive: true }); fs.writeFileSync(path.join(dir, name), buf); return { name, sha: sha(buf), size: buf.length }; };

/** Note a step: the file was `before` and the editor made it `after`. Starts a new history when the file is not as the last one left it. */
export function record(file, before, after) {
  const dir = place(file); let h = load(dir);
  if (!h || h.states[h.at]?.sha !== sha(before)) { // a new file, or one changed by something else since the last step
    if (h) for (const s of h.states) drop(dir, s);
    h = { states: [], at: -1, next: 1 };
    h.states.push(snapshot(dir, h, before)); h.at = 0;
  }
  for (const s of h.states.splice(h.at + 1)) drop(dir, s); // what could have been redone is gone
  h.states.push(snapshot(dir, h, after)); h.at = h.states.length - 1;
  let total = h.states.reduce((n, s) => n + s.size, 0);
  while (h.states.length > 2 && (h.states.length > STEPS || total > MAX_BYTES)) { const s = h.states.shift(); total -= s.size; drop(dir, s); h.at--; }
  save(dir, h);
}

/** { canUndo, canRedo } for a file as it is now. */
export function state(file) {
  let dir; try { dir = place(file); } catch { return { canUndo: false, canRedo: false }; }
  const h = load(dir); if (!h) return { canUndo: false, canRedo: false };
  let current; try { current = sha(fs.readFileSync(file)); } catch { return { canUndo: false, canRedo: false }; }
  const here = h.states[h.at]?.sha === current;
  return { canUndo: here && h.at > 0, canRedo: here && h.at < h.states.length - 1 };
}

function move(file, dir) {
  const d = place(file), h = load(d);
  if (!h) throw new Error(dir < 0 ? 'There is nothing to undo.' : 'There is nothing to redo.');
  const buf = fs.readFileSync(file);
  if (h.states[h.at]?.sha !== sha(buf)) throw new Error('The document was changed by something else since your last edit, so Undo and Redo cannot be used on it any more. Your next edit starts them again.');
  const to = h.at + dir;
  if (to < 0) throw new Error('There is nothing to undo.');
  if (to >= h.states.length) throw new Error('There is nothing to redo.');
  const data = fs.readFileSync(path.join(d, h.states[to].name));
  if (sha(data) !== h.states[to].sha) throw new Error('The saved copy of that step is damaged, so it cannot be used.');
  changes.saveFile(file, data, { source: 'you', label: dir < 0 ? 'undo' : 'redo' });
  h.at = to; save(d, h);
  return dir < 0 ? 'Undone.' : 'Redone.';
}
export const undo = (file) => move(file, -1);
export const redo = (file) => move(file, 1);
