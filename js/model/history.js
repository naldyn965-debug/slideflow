// Unified Undo / Redo (Native N5): the history ENGINE. It is pure: no DOM, no edit-state import, no storage. It knows nothing of elements, slides or the file; its host (js/model/edit-state.js) hands it three functions:
//   capture()      -> an opaque, IMMUTABLE snapshot of everything the preview has changed (the edit-state's own records, nothing of the file)
//   restore(snap)  -> put the host's content back to that snapshot
//   same(a, b)     -> whether two snapshots hold the same content
// What a history entry is: { id, label, before, after, meta, key, t }. `before` / `after` are snapshots of the WHOLE edit-state around one logical action, so undoing means "restore `before`" and redoing "restore `after`":
// nothing is reconstructed from steps, so an undo can never leave a half-reverted state, and ids, records and their order come back exactly as they were. Snapshots share their records (they are immutable, the host
// freezes them), so an entry costs a few pointers per record, not a copy of the records.
//
// ONE LOGICAL ACTION = ONE ENTRY. run(label, fn, opts) takes a snapshot, runs `fn` (synchronously), takes another, and keeps ONE entry when the content differs. A run inside another run is part of the outer one (depth counter),
// so duplicating a group, deleting an element with everything inside it, aligning several elements or dropping a layer is a single step however many records it touches. A run that changes nothing (a refused call, a
// no-op, an all-or-nothing batch that put everything back) leaves no entry, no redo is lost and nothing moves. If `fn` throws, what it changed is still recorded (the content IS different) and the error is rethrown.
//   opts.meta      an object the caller keeps (the engine stores the reference, so it may be completed after the run): { slide, selBefore, selAfter } for the page (which slide the action was on and what was selected
//                  before / after); the engine never reads it, except that a coalesced run takes over the newer `selAfter`.
//   opts.coalesce  a string key. A run with the same key as the entry on top, within `coalesceMs` of it, with nothing undone / redone / recorded in between, and starting from the content that entry ended with, is MERGED into
//                  it (the entry keeps its `before`, takes the new `after`). This is how dragging in a colour picker (dozens of `input` events) is one step. A merged entry that ends where it began is dropped.
//   opts.annul     the run is an automatic clean-up of the previous action (an empty new text box that was removed again): when it brings the content back to what the entry on top began with, that entry is REMOVED instead
//                  of getting a partner (the add and its removal cancel), and the redo list goes.
// A new entry clears the redo list. The undo list holds at most `limit` entries; the oldest ones fall off the far end (`dropped` counts them): the history has a boundary and says so.
// undo() / redo() are refused while a run is open or while one is being applied ('busy'), and with nothing to do ('empty').
export const HISTORY_LIMIT = 100;
export const COALESCE_MS = 1000;

const view = (e) => ({ id: e.id, label: e.label, meta: e.meta ? { ...e.meta } : {} });

/** A new, empty history over a host's snapshots. `now` and `coalesceMs` exist for the tests. */
export function createHistory({ capture, restore, same, limit = HISTORY_LIMIT, now = Date.now, coalesceMs = COALESCE_MS }) {
  if (typeof capture !== 'function' || typeof restore !== 'function' || typeof same !== 'function') throw new TypeError('history: capture, restore and same are required');
  const max = Number.isInteger(limit) && limit >= 1 ? limit : HISTORY_LIMIT;
  let undos = []; // oldest first; the last one is the next undo
  let redos = []; // the last one is the next redo
  let depth = 0; let applying = false; let nextId = 1; let dropped = 0;
  let touched = null; // the entry the latest recorded run created or merged into; undo / redo / clear / a break set it to null (nothing merges across them)
  const listeners = new Set();
  const tell = () => { for (const f of [...listeners]) { try { f(); } catch { /* a listener must not break the history */ } } };

  function record(label, before, after, opts, t) {
    if (same(before, after)) return; // nothing changed: no entry, the redo list and the coalescing stay as they are
    const top = undos[undos.length - 1];
    if (opts.annul && top && same(top.after, before) && same(top.before, after)) { undos.pop(); redos = []; touched = null; tell(); return; }
    const key = typeof opts.coalesce === 'string' && opts.coalesce ? opts.coalesce : null;
    if (key && top && touched === top && top.key === key && t - top.t <= coalesceMs && same(top.after, before)) {
      if (same(top.before, after)) { undos.pop(); touched = null; tell(); return; } // back where it began: the merged step changes nothing, so it is not a step
      top.after = after; top.t = t;
      if (opts.meta && opts.meta.selAfter !== undefined) top.meta = { ...(top.meta || {}), selAfter: opts.meta.selAfter };
      tell(); return;
    }
    const entry = { id: nextId++, label: String(label || 'Edit'), before, after, meta: opts.meta || null, key, t };
    undos.push(entry); redos = []; touched = entry;
    while (undos.length > max) { undos.shift(); dropped++; }
    tell();
  }

  return {
    /** Run `fn` (synchronously) as ONE logical action and return what it returns. See the header. */
    run(label, fn, opts = {}) {
      if (applying || depth > 0) return fn(); // part of the action that is already open (or an undo being applied: nothing is recorded then)
      depth++;
      const before = capture(); const t = now();
      try { return fn(); } finally { depth--; record(label, before, capture(), opts || {}, t); }
    },
    /** Step back: restore the content from before the latest action. Returns { ok: true, entry: { id, label, meta } } or { ok: false, reason: 'busy' | 'empty' }. */
    undo() {
      if (applying || depth > 0) return { ok: false, reason: 'busy' };
      const e = undos[undos.length - 1]; if (!e) return { ok: false, reason: 'empty' };
      applying = true; try { restore(e.before); } finally { applying = false; }
      undos.pop(); redos.push(e); touched = null; tell();
      return { ok: true, entry: view(e) };
    },
    /** Step forward again: restore the content the latest undone action ended with. Same result shape as undo(). */
    redo() {
      if (applying || depth > 0) return { ok: false, reason: 'busy' };
      const e = redos[redos.length - 1]; if (!e) return { ok: false, reason: 'empty' };
      applying = true; try { restore(e.after); } finally { applying = false; }
      redos.pop(); undos.push(e); touched = null; tell();
      return { ok: true, entry: view(e) };
    },
    /** Nothing merges into the entry on top any more (a selection changed, another gesture began). */
    breakCoalesce() { touched = null; },
    /** Forget everything (the deck is closing). */
    clear() { const had = undos.length || redos.length; undos = []; redos = []; touched = null; dropped = 0; if (had) tell(); },
    /** Call `fn` after every change of the lists (the page's buttons). Returns the function that stops it. */
    subscribe(fn) { listeners.add(fn); return () => listeners.delete(fn); },
    get canUndo() { return undos.length > 0 && !applying && depth === 0; },
    get canRedo() { return redos.length > 0 && !applying && depth === 0; },
    get undoLabel() { const e = undos[undos.length - 1]; return e ? e.label : ''; },
    get redoLabel() { const e = redos[redos.length - 1]; return e ? e.label : ''; },
    get undoCount() { return undos.length; },
    get redoCount() { return redos.length; },
    /** Entries lost off the far end of the undo list because of the limit. */
    get dropped() { return dropped; },
    get limit() { return max; },
    /** True while a run is open (an action is being made). */
    get busy() { return applying || depth > 0; },
    /** The labels of the undo list, oldest first, and of the redo list, the next redo first (diagnostics and tests). */
    undoLabels() { return undos.map((e) => e.label); },
    redoLabels() { return redos.slice().reverse().map((e) => e.label); },
  };
}
