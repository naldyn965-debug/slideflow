// The execution layer (E2, ADR-1): runs commands, records their patches in an ordered journal, undoes and redoes them, and replays a journal. Headless: it needs the parsed deck (parsePptx) and its edit-state, no UI.
//
//   const log = createCommandLog(parsed);                         (uses the deck's own edit-state, editStateOf(parsed); `{ edits, registry, effective: false }` are options)
//   const r = await log.execute('selection.align', { ids: [...], mode: 'left' });   -> { ok: true, changed, seq, label, result, patch } | { ok: false, reason, detail? }
//   await log.undo(); await log.redo(); log.journal();  await replayJournal(parsed, journal);
//
// HOW A COMMAND RUNS (this is the whole design, ADR-1 in code)
//   1. The arguments are checked and normalised against the command's declared shape (js/model/command-registry.js).
//   2. A throw-away COPY of the deck's edit-state is made from its content and its id ledger. The command runs on the copy, through the edit-state methods the UI uses. If it is refused (or throws), the copy is dropped: the deck's state
//      was never touched, so a command is all or nothing, by construction, however many operations it makes (batch).
//   3. The PATCH is the exact difference between the content before and the copy's content after (js/model/patch.js): every record as it was and as it is, the order of every slot, the ids issued. It is applied to the deck's edit-state
//      with the same applyPatch that undo, redo and replay use, as ONE history step (edits.history: N5 sees one step, named like the command). Execution, undo, redo and replay are therefore the same operation on the same data.
//   4. The journal entry keeps the COMMAND (name, version, the normalised arguments: what the person asked for), the PATCH (what happened), the checksums of the content before and after and, from the Effective Document State (E1),
//      the signature before and after and the counts of the change (ADR-8's numbers: modified existing elements, slides touched, removed). Replay uses the patch and the checksums; it never runs the command.
//
// Calls are queued: execute / undo / redo / load run one at a time, in the order they were called, so a caller that does not wait cannot interleave two commands. A change made to the edit-state by anything else while a command
// is running is detected (the content is compared before the patch is applied) and the command is refused with 'conflict'.
import { createEditState, editStateOf } from './edit-state.js';
import { buildScene } from './scene.js';
import { resolveScene } from './resolve.js';
import { effectiveDocument, effectiveSignature, diffEffective, sceneInputs } from './effective.js';
import { parseId } from './identity.js';
import { checkArgs } from './command-registry.js';
import { createDefaultRegistry } from './command-set.js';
import * as P from './patch.js';

const clone = (v) => (v === undefined ? undefined : JSON.parse(JSON.stringify(v)));
const deepFreeze = (o) => { if (o && typeof o === 'object' && !Object.isFrozen(o)) { Object.freeze(o); for (const k of Object.keys(o)) deepFreeze(o[k]); } return o; };
const isObj = (v) => v !== null && typeof v === 'object' && !Array.isArray(v);
const pick = (content, names) => Object.fromEntries(names.map((k) => [k, content[k]]));
const refuse = (reason, detail, extra = {}) => ({ ok: false, reason, ...(detail ? { detail } : {}), ...extra });

/** Run command `name` on the copy `ed` and return what it returned ({ ok, result } or { ok: false, reason }); depth counts batches. No patch, no journal: createCommandLog builds those. */
async function runOn(parsed, registry, ed, name, args, depth) {
  const def = registry.get(name); if (!def) return refuse('unknown-command', name);
  const v = checkArgs(def.args, args === undefined ? {} : args); if (!v.ok) return refuse('bad-args', v.detail);
  const sceneOf = async (i) => { const part = parsed.slides[i].part; const sc = await buildScene(parsed, i, sceneInputs(ed, part)); await resolveScene(sc); return sc; }; // (as the renderer and effective.js build one: the records of the copy, then resolve)
  const slideIndexOf = (id) => { const q = parseId(id); return q ? parsed.slides.findIndex((s) => s.part === q.part) : -1; };
  const ctx = {
    parsed, edits: ed, depth, slideCount: parsed.slides.length, slideIndexOf, slideIndexOfPart: (part) => parsed.slides.findIndex((s) => s.part === part),
    scene: sceneOf, sceneOf: async (id) => { const i = slideIndexOf(id); return i < 0 ? null : sceneOf(i); }, effective: () => effectiveDocument(parsed, ed, { fresh: true }),
    run: (n, a) => runOn(parsed, registry, ed, n, a, depth + 1),
  };
  let res; try { res = await def.run(ctx, v.value); } catch (e) { return refuse('command-failed', String(e && e.message || e)); }
  if (!isObj(res) || typeof res.ok !== 'boolean') return refuse('bad-result', `${name} returned no { ok }`);
  return res.ok ? { ok: true, result: res.result === undefined ? undefined : clone(res.result), def, args: v.value } : refuse(res.reason || 'refused', res.detail);
}

/** A new command log over an opened deck (see the header). Options: edits (default editStateOf(parsed)), registry (default: the built-in commands), effective (default true: keep the E1 signatures and counts in the journal; false skips building the effective state). */
export function createCommandLog(parsed, opts = {}) {
  const edits = opts.edits || editStateOf(parsed); const registry = opts.registry || createDefaultRegistry(); const wantEff = opts.effective !== false;
  const entries = []; let cursor = 0; let nextSeq = 1; let chain = Promise.resolve(); let lastEff = null; // lastEff = { doc, version }: the effective state of the deck's content as the last step left it
  const base = { content: P.contentDigest(edits.contentSnapshot()), ledger: edits.idLedger() };
  const queue = (fn) => { const p = chain.then(fn, fn); chain = p.catch(() => {}); return p; };
  const effNow = async () => { if (!wantEff) return null; if (lastEff && lastEff.version === edits.version) return lastEff.doc; const doc = await effectiveDocument(parsed, edits); lastEff = { doc, version: edits.version }; return doc; };
  const view = (e) => deepFreeze(clone(e));

  /** Write the content `next` (restricted to the slots a patch touches) and the ids it issues to the deck's edit-state: the one place that changes the deck's state. */
  const write = (next, slots, issued, label) => edits.applyContent(pick(next, slots), issued || null, label);

  async function executeNow(name, args) {
    const def0 = registry.get(name); if (!def0) return refuse('unknown-command', name);
    let effBefore = null; try { effBefore = await effNow(); } catch (e) { return refuse('effective-failed', String(e && e.message || e)); } // (nothing has changed yet)
    const before = edits.contentSnapshot(); const lb = edits.idLedger();
    const copy = createEditState({ idLedger: lb }); if (!copy.applyContent(before, null, 'seed').ok) return refuse('internal', 'the copy could not be made');
    const run = await runOn(parsed, registry, copy, name, args, 0); if (!run.ok) return { ...run, command: name };
    const after = copy.contentSnapshot(); const patch = P.buildPatch(before, after, lb, copy.idLedger());
    if (!patch) return { ok: true, changed: false, command: name, args: run.args, result: run.result };
    const cur = edits.contentSnapshot(); if (!P.sameContent(cur, before)) return refuse('conflict', 'the edit-state changed while the command ran', { command: name }); // (nothing awaits between this check and the write)
    const ap = P.applyPatch(cur, patch); if (!ap.ok) return refuse(ap.reason === 'conflict' ? 'conflict' : 'patch-failed', ap.detail, { command: name });
    if (!P.sameContent(ap.content, after)) return refuse('patch-mismatch', 'applying the patch did not give the content the command produced', { command: name });
    const label = run.def.label(run.args);
    write(ap.content, ap.slots, patch.ledger, label);
    const entry = { seq: nextSeq++, label, command: { name, version: run.def.version, args: run.args }, intent: run.def.intent(run.args), result: run.result === undefined ? null : run.result, patch, digest: { before: P.contentDigest(before), after: P.contentDigest(after) } };
    let effectiveError = null; // (the patch is applied already: whatever happens now, the step must be in the journal, so a failure to build the effective state is recorded, not thrown)
    if (wantEff) { try { const effAfter = await effNow(); entry.effective = { before: effectiveSignature(effBefore), after: effectiveSignature(effAfter), impact: diffEffective(effBefore, effAfter).counts }; } catch (e) { effectiveError = String(e && e.message || e); } }
    entries.length = cursor; entries.push(deepFreeze(entry)); cursor = entries.length; // (a new step ends the redo branch; its seq numbers are never used again)
    return { ok: true, changed: true, seq: entry.seq, command: name, args: run.args, label, result: run.result, patch: entry.patch, ...(entry.effective ? { effective: entry.effective } : {}), ...(effectiveError ? { effectiveError } : {}) };
  }

  async function stepNow(dir) {
    const back = dir === 'back'; const e = back ? entries[cursor - 1] : entries[cursor];
    if (!e) return refuse('empty');
    const cur = edits.contentSnapshot(); const need = back ? e.digest.after : e.digest.before; const want = back ? e.digest.before : e.digest.after;
    if (P.contentDigest(cur) !== need) return refuse('conflict', `the content is not what step ${e.seq} ${back ? 'ended' : 'began'} with: something else changed it`, { seq: e.seq });
    const ap = P.applyPatch(cur, e.patch, dir); if (!ap.ok) return refuse(ap.reason === 'conflict' ? 'conflict' : 'patch-failed', ap.detail, { seq: e.seq });
    if (P.contentDigest(ap.content) !== want) return refuse('diverged', `step ${e.seq}: the patch did not give the recorded content`, { seq: e.seq });
    write(ap.content, ap.slots, back ? null : e.patch.ledger, `${back ? 'Undo' : 'Redo'} ${e.label}`);
    cursor += back ? -1 : 1;
    let effectiveMatches = null;
    if (wantEff && e.effective) { const doc = await effNow(); effectiveMatches = effectiveSignature(doc) === (back ? e.effective.before : e.effective.after); }
    return { ok: true, seq: e.seq, label: e.label, effectiveMatches };
  }

  /** The journal as plain JSON: schema, base (the content checksum and the id ledger when the log began), the entries (applied ones first, then the ones an undo left to redo), the cursor and the id ledger now (it only grows: an undone step's ids stay issued). */
  function journalNow() {
    const first = entries[0]; const sig = first && first.effective && first.digest.before === base.content ? first.effective.before : null;
    return clone({ schema: P.JOURNAL_SCHEMA, kind: P.JOURNAL_KIND, base: { content: base.content, ledger: base.ledger, signature: sig }, cursor, ledger: edits.idLedger(), entries });
  }

  async function loadNow(raw) {
    if (entries.length) return refuse('not-empty', 'load needs a log with no steps');
    const rd = readJournal(raw); if (!rd.ok) return rd;
    const rp = await replayOn(parsed, edits, rd.journal, { effective: wantEff });
    if (!rp.ok) return rp;
    const before = edits.contentSnapshot(); const lb = edits.idLedger();
    const patch = P.buildPatch(before, rp.content, lb, rp.ledger);
    if (patch) { const ap = P.applyPatch(before, patch); if (!ap.ok || !P.sameContent(ap.content, rp.content)) return refuse('patch-failed', ap.detail); write(ap.content, ap.slots, patch.ledger, 'Load journal'); }
    for (const e of rd.journal.entries) entries.push(deepFreeze(clone(e)));
    cursor = rd.journal.cursor; nextSeq = (entries.length ? entries[entries.length - 1].seq : 0) + 1; lastEff = null;
    return { ok: true, applied: cursor, entries: entries.length };
  }

  return {
    registry,
    execute: (name, args) => queue(() => executeNow(name, args)),
    /** Run several commands in order, each as its own step; stops at the first that is refused. Returns { ok, results: [...] }. */
    executeAll: (list) => queue(async () => { const results = []; for (const [name, args] of list) { const r = await executeNow(name, args); results.push(r); if (!r.ok) return { ok: false, results }; } return { ok: true, results }; }),
    undo: () => queue(() => stepNow('back')),
    redo: () => queue(() => stepNow('forward')),
    /** Load a journal into a log that has no steps, on a deck whose content is the journal's base: the patches are replayed and checked (nothing is run), all or nothing. */
    load: (raw) => queue(() => loadNow(raw)),
    journal: journalNow,
    entries: () => entries.map(view), entry: (seq) => { const e = entries.find((x) => x.seq === seq); return e ? view(e) : null; },
    get cursor() { return cursor; }, get length() { return entries.length; }, get canUndo() { return cursor > 0; }, get canRedo() { return cursor < entries.length; },
    get edits() { return edits; },
  };
}

// ---------- journals from outside ----------
/**
 * A journal from outside (a file, a message): the current schema as it is, an older one through JOURNAL_MIGRATIONS, a newer one refused; then every part is checked: each patch (readPatch: schema, shape, checksum), the command record, the cursor, and
 * that the checksums chain (each step begins with the content the one before ended with, the first with the journal's base), so steps cannot be reordered, dropped or swapped without being found. Returns { ok: true, journal } or { ok: false, reason, detail, at? }.
 */
export function readJournal(raw, opts = {}) {
  const cur = opts.current || P.JOURNAL_SCHEMA; const m = P.migrate(raw, cur, opts.migrations || P.JOURNAL_MIGRATIONS); if (!m.ok) return m;
  const j = m.doc; const no = (reason, detail, at) => ({ ok: false, reason, ...(detail ? { detail } : {}), ...(at !== undefined ? { at } : {}) });
  if (j.kind !== P.JOURNAL_KIND) return no('not-a-journal');
  if (!isObj(j.base) || typeof j.base.content !== 'string' || !Array.isArray(j.entries) || !Number.isInteger(j.cursor) || j.cursor < 0 || j.cursor > j.entries.length) return no('malformed', 'base, entries or cursor');
  if (j.ledger !== undefined && !isObj(j.ledger)) return no('malformed', 'ledger');
  let prev = j.base.content; let lastSeq = 0;
  for (let i = 0; i < j.entries.length; i++) {
    const e = j.entries[i];
    if (!isObj(e) || !Number.isInteger(e.seq) || e.seq <= lastSeq || typeof e.label !== 'string' || !isObj(e.command) || typeof e.command.name !== 'string' || !Number.isInteger(e.command.version) || !isObj(e.command.args) || !isObj(e.digest) || typeof e.digest.before !== 'string' || typeof e.digest.after !== 'string') return no('malformed', `entry ${i}`, i);
    lastSeq = e.seq;
    const p = P.readPatch(e.patch, opts.patch || {}); if (!p.ok) return no(p.reason, `entry ${i}: ${p.detail || ''}`.trim(), i);
    if (e.digest.before !== prev) return no('broken-chain', `entry ${i} does not begin with the content the one before it ended with`, i);
    prev = e.digest.after;
  }
  return { ok: true, journal: j };
}

/** Replay the applied steps of `journal` (checked by readJournal) onto a copy of `target`'s content: patches only, each checked against its recorded checksums and, when the entry has them, against the effective signature. Returns { ok: true, content, ledger, applied } or { ok: false, reason, detail, at }. `target` is not changed. */
async function replayOn(parsed, target, journal, { effective = true } = {}) {
  const copy = createEditState(); copy.applyContent(target.contentSnapshot(), target.idLedger(), 'seed');
  if (P.contentDigest(copy.contentSnapshot()) !== journal.base.content) return refuse('base-mismatch', 'the deck is not in the state this journal began with');
  if (journal.base.ledger) copy.applyContent({}, journal.base.ledger, 'seed');
  if (effective && journal.base.signature) { const sig = effectiveSignature(await effectiveDocument(parsed, copy, { fresh: true })); if (sig !== journal.base.signature) return refuse('base-mismatch', 'the effective state at the start is not the journal\'s', { at: -1 }); }
  for (let i = 0; i < journal.cursor; i++) {
    const e = journal.entries[i]; const cur = copy.contentSnapshot();
    if (P.contentDigest(cur) !== e.digest.before) return refuse('diverged', `step ${e.seq}: the content before it is not what was recorded`, { at: i });
    const ap = P.applyPatch(cur, e.patch); if (!ap.ok) return refuse(ap.reason === 'conflict' ? 'conflict' : 'patch-failed', `step ${e.seq}: ${ap.detail || ap.reason}`, { at: i });
    if (P.contentDigest(ap.content) !== e.digest.after) return refuse('diverged', `step ${e.seq}: the content after it is not what was recorded`, { at: i });
    copy.applyContent(pick(ap.content, ap.slots), e.patch.ledger || null, e.label);
    if (effective && e.effective) { const sig = effectiveSignature(await effectiveDocument(parsed, copy, { fresh: true })); if (sig !== e.effective.after) return refuse('diverged', `step ${e.seq}: the effective state after it is not what was recorded`, { at: i }); }
  }
  if (journal.ledger) copy.applyContent({}, journal.ledger, 'seed'); // (the ids of steps that were undone and dropped stay issued)
  return { ok: true, content: copy.contentSnapshot(), ledger: copy.idLedger(), applied: journal.cursor };
}

/**
 * Replay a journal on a FRESH edit-state of the deck (`edits`, default: a new one that is not the deck's own, so the deck's edits are not touched) and return a command log in the state the journal left. Patches only: no command runs, and the
 * registry is not consulted (a journal can be replayed by code that does not know the commands). All or nothing: { ok: true, log, edits } or { ok: false, reason, detail, at? }.
 */
export async function replayJournal(parsed, raw, opts = {}) {
  const edits = opts.edits || createEditState(); const log = createCommandLog(parsed, { ...opts, edits });
  const r = await log.load(raw); return r.ok ? { ok: true, log, edits, applied: r.applied } : r;
}
