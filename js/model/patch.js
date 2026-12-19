// Authoritative patches (E2, ADR-1). Pure functions and plain data: no DOM, no I/O, no clock, no randomness, no imports. Nothing here knows what a command is, what an element is or how a deck is read: a PATCH is the exact
// difference between two states of the CONTENT of the edit-state (the eight slots js/model/edit-state.js keeps: moves, resizes, texts, styles, added, deleted, stacks, rotations), and this module only compares,
// applies, inverts, checks and migrates such differences.
//
// CONTENT (what edits.contentSnapshot() returns): { moves: [[key, record], ...], resizes, texts, styles, added, deleted, stacks, rotations }. Every slot is an ORDERED list of [key, record]; the order IS part of the content
// (the stacking order of the elements made in the preview is the order of `added`, the order of deletions is the order of `deleted`, a reordered level is a record of `stacks`).
//
// A PATCH (schema 1) is plain JSON:
//   { schema: 1, kind: 'sf-patch',
//     slots:  { <slot>: { ops: [ { key, before, after } ], order?: { before: [key...], after: [key...] } } },     only the slots that changed
//     ledger: { shapes: { part: [n...] }, rels: { part: [n...] } },                                              only when ids were issued (the id ledger of E1 is monotonic: it is never rolled back, so only ever added to)
//     digest: '<16 hex>' }                                                                                       a checksum of the rest (it finds corruption, it is not a signature)
//   op.before = the record as it was (null: the key did not exist), op.after = the record as it is (null: the key is gone). So an op is a creation (before null), a deletion (after null) or a replacement (both), and it holds the
//   EXACT records, not an instruction: nothing is recomputed when a patch is applied.
//   order: the key order of the slot before and after. It is written only when the order is not what the ops alone give (the keys that remain keep their places, created keys are appended in the order of the ops): a deleted
//   element that comes back by an undo, a reordering of the elements made in the preview (`added` changes order with no record changing at all). Written, it holds the COMPLETE order both ways.
//   ops are listed in one fixed order: the keys of the old state in their order (deleted or replaced), then the created keys in the order of the new state. The same input always gives the same patch, byte for byte.
//
// APPLYING (applyPatch) checks every precondition first and changes nothing when one fails: each op.before must be exactly what the content holds now (canonical comparison), and an `order.before` exactly the key order it has now.
// Inverting (invertPatch) swaps before and after (and the two orders); an inverse issues no ids (a number is never given back). The patch of a command, its inverse and a replay are the same operation on the same data, so
// they cannot drift apart (ADR-1: replay never re-runs a command).
//
// SCHEMA VERSIONING. PATCH_SCHEMA / JOURNAL_SCHEMA are the versions this code writes. readPatch / readJournal accept the current version, step an older one up through a chain of migrations (PATCH_MIGRATIONS[n] turns
// version n into n + 1; there is none yet because schema 1 is the first version), and refuse a NEWER one ('future-schema') instead of reading part of it. A format change = a new number + a migration from the old one.
export const PATCH_SCHEMA = 1;
export const JOURNAL_SCHEMA = 1;
export const PATCH_KIND = 'sf-patch';
export const JOURNAL_KIND = 'sf-command-journal';
export const SLOTS = Object.freeze(['moves', 'resizes', 'texts', 'styles', 'added', 'deleted', 'stacks', 'rotations']);
export const PATCH_MIGRATIONS = Object.freeze({});
export const JOURNAL_MIGRATIONS = Object.freeze({});

const isObj = (v) => v !== null && typeof v === 'object' && !Array.isArray(v);
const posInt = (n) => Number.isInteger(n) && n >= 1 && n <= 2147483647;
const num = (v) => typeof v === 'number' && Number.isFinite(v);
const clone = (v) => (v === undefined ? undefined : JSON.parse(JSON.stringify(v)));
const sameList = (a, b) => a.length === b.length && a.every((x, i) => x === b[i]);

// ---------- canonical form and checksums ----------
const sorted = (v) => { if (Array.isArray(v)) return v.map(sorted); if (isObj(v)) { const o = {}; for (const k of Object.keys(v).sort()) if (v[k] !== undefined) o[k] = sorted(v[k]); return o; } return v; };
/** The canonical text of plain data: keys sorted, `undefined` left out (a record whose key holds undefined equals one without the key). Two values are the same content exactly when their canonical texts are equal. */
export const canon = (v) => JSON.stringify(sorted(v));
const fnv = (s, seed) => { let h = seed >>> 0; for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 0x01000193) >>> 0; } return h.toString(16).padStart(8, '0'); };
/** 16 hex digits of a text (two FNV-1a passes). A checksum for finding corruption and divergence, not a cryptographic hash. */
export const checksum = (s) => fnv(s, 0x811c9dc5) + fnv(s.split('').reverse().join(''), 0x1b873593);

export const emptyContent = () => Object.fromEntries(SLOTS.map((k) => [k, []]));

/** Whether `c` has the shape of a content: every slot a list of [string key, object record] with no key twice. Returns null when it is, else a sentence. */
export function contentProblem(c) {
  if (!isObj(c)) return 'content is not an object';
  for (const k of Object.keys(c)) if (!SLOTS.includes(k)) return `unknown slot ${k}`;
  for (const k of SLOTS) {
    const l = c[k]; if (!Array.isArray(l)) return `slot ${k} is not a list`;
    const seen = new Set();
    for (const x of l) { if (!Array.isArray(x) || x.length !== 2 || typeof x[0] !== 'string' || !isObj(x[1])) return `slot ${k} holds an entry that is not [key, record]`; if (seen.has(x[0])) return `slot ${k} holds the key ${x[0]} twice`; seen.add(x[0]); }
  }
  return null;
}

/** The checksum of a whole content (all slots, in their order). Equal content gives an equal digest; the order of keys inside a record does not matter. */
export function contentDigest(c) { return checksum(canon(SLOTS.map((k) => [k, c[k] || []]))); }
/** Whether two contents are exactly the same (records canonical, key order of each slot equal). */
export function sameContent(a, b) { return canon(SLOTS.map((k) => [k, a[k] || []])) === canon(SLOTS.map((k) => [k, b[k] || []])); }

// ---------- records: the shape each slot's record must have ----------
const finite = (...vs) => vs.every(num);
const xy = (o, a, b) => isObj(o) && finite(o[a], o[b]);
const RECORD = {
  moves: (r) => xy(r.slideDelta, 'dx', 'dy') && xy(r.localDelta, 'dx', 'dy') && xy(r.origin, 'x', 'y') && xy(r.position, 'x', 'y'),
  resizes: (r) => isObj(r.slideFrame) && finite(r.slideFrame.w, r.slideFrame.h, r.slideFrame.tx, r.slideFrame.ty) && isObj(r.scale) && finite(r.scale.sx, r.scale.sy) && isObj(r.origin) && finite(r.origin.x, r.origin.y, r.origin.w, r.origin.h) && isObj(r.extent) && finite(r.extent.w, r.extent.h) && xy(r.localShift, 'dx', 'dy') && xy(r.position, 'x', 'y'),
  rotations: (r) => finite(r.rot) && isObj(r.origin) && finite(r.origin.rot),
  texts: (r) => Array.isArray(r.paras) && r.paras.every((p) => isObj(p) && Number.isInteger(p.p) && Array.isArray(p.runs)),
  styles: (r) => isObj(r.was),
  added: (r) => typeof r.kind === 'string' && r.kind !== '' && posInt(r.xmlId),
  deleted: (r) => typeof r.role === 'string' && typeof r.cause === 'string',
  stacks: (r) => Array.isArray(r.orig) && r.orig.every((x) => typeof x === 'string') && Array.isArray(r.order) && r.order.every((x) => typeof x === 'string'),
};
/** Whether a record is well formed for its slot (the id or key it carries is the key it is stored under, a part name, the numbers it holds are finite): a hand-made or damaged patch cannot put a malformed record in. Returns null or a sentence. */
export function recordProblem(slot, key, rec) {
  if (!isObj(rec)) return 'not an object';
  if (slot === 'stacks') { if (rec.key !== key) return 'key does not match'; } else if (rec.id !== key) return 'id does not match the key';
  if (typeof rec.part !== 'string' || !rec.part) return 'no part';
  const f = RECORD[slot]; return f && f(rec) ? null : `malformed ${slot} record`;
}

// ---------- keys ----------
/** The key order a slot has after `ops` are applied to `keys` with nothing else said: the remaining keys keep their places, created keys are appended in the order of the ops. dir 'back' = the inverse (the ops swapped). */
export function naturalKeys(keys, ops, dir = 'forward') {
  const back = dir === 'back'; const made = (o) => (back ? o.after === null : o.before === null); const gone = (o) => (back ? o.before === null : o.after === null);
  const drop = new Set(ops.filter(gone).map((o) => o.key)); const out = keys.filter((k) => !drop.has(k));
  for (const o of ops) if (made(o)) out.push(o.key);
  return out;
}

// ---------- building a patch ----------
const ledgerNew = (a, b) => {
  const out = {};
  for (const w of ['shapes', 'rels']) {
    const m = {}; const A = (a && a[w]) || {}; const B = (b && b[w]) || {};
    for (const p of Object.keys(B).sort()) { const had = new Set(A[p] || []); const add = (B[p] || []).filter((n) => !had.has(n)).sort((x, y) => x - y); if (add.length) m[p] = add; }
    if (Object.keys(m).length) out[w] = m;
  }
  return out;
};
const ledgerEmpty = (l) => !l || (!Object.keys(l.shapes || {}).length && !Object.keys(l.rels || {}).length);
const bodyOf = (p) => ({ schema: p.schema, kind: p.kind, slots: p.slots, ...(p.ledger ? { ledger: p.ledger } : {}) });
/** Put the schema, the kind and the checksum on a patch body ({ slots, ledger? }). */
export function sealPatch({ slots, ledger }, schema = PATCH_SCHEMA) {
  const p = { schema, kind: PATCH_KIND, slots, ...(!ledgerEmpty(ledger) ? { ledger } : {}) };
  return { ...p, digest: checksum(canon(bodyOf(p))) };
}

/**
 * The patch that turns content `a` into content `b` (both contents as edits.contentSnapshot() makes them), or null when they are the same content and `ledgerB` holds no number `ledgerA` does not (ledgers = edits.idLedger()).
 * Records are copied (the patch shares nothing with the arguments).
 */
export function buildPatch(a, b, ledgerA = null, ledgerB = null) {
  const pa = contentProblem(a); const pb = contentProblem(b); if (pa || pb) throw new TypeError(`buildPatch: ${pa || pb}`);
  const slots = {};
  for (const slot of SLOTS) {
    const A = a[slot]; const B = b[slot]; const mA = new Map(A); const mB = new Map(B); const ops = [];
    for (const [k, ra] of A) { const rb = mB.get(k); if (rb === undefined) ops.push({ key: k, before: clone(ra), after: null }); else if (canon(ra) !== canon(rb)) ops.push({ key: k, before: clone(ra), after: clone(rb) }); }
    for (const [k, rb] of B) if (!mA.has(k)) ops.push({ key: k, before: null, after: clone(rb) });
    const ka = A.map((x) => x[0]); const kb = B.map((x) => x[0]);
    const natural = sameList(naturalKeys(ka, ops), kb) && sameList(naturalKeys(kb, ops, 'back'), ka);
    if (ops.length || !natural) slots[slot] = natural ? { ops } : { ops, order: { before: ka, after: kb } };
  }
  const ledger = ledgerNew(ledgerA, ledgerB);
  if (!Object.keys(slots).length && ledgerEmpty(ledger)) return null;
  return sealPatch({ slots, ledger });
}

/** The inverse of a patch: what undoes it. before and after swap in every op, the two key orders swap, and no ids are issued (the ledger never gives a number back). */
export function invertPatch(p) {
  const slots = {};
  for (const [slot, s] of Object.entries(p.slots)) slots[slot] = { ops: s.ops.map((o) => ({ key: o.key, before: clone(o.after), after: clone(o.before) })), ...(s.order ? { order: { before: [...s.order.after], after: [...s.order.before] } } : {}) };
  return sealPatch({ slots }, p.schema);
}

// ---------- checking a patch ----------
/** Whether `p` is a well-formed patch of the CURRENT schema with the right checksum: { ok: true } or { ok: false, reason, detail }. reason: 'not-a-patch', 'future-schema', 'bad-schema', 'malformed', 'bad-record', 'bad-digest'. */
export function checkPatch(p) {
  const no = (reason, detail) => ({ ok: false, reason, detail });
  if (!isObj(p) || p.kind !== PATCH_KIND) return no('not-a-patch');
  if (!Number.isInteger(p.schema) || p.schema < 1) return no('bad-schema');
  if (p.schema > PATCH_SCHEMA) return no('future-schema', `patch schema ${p.schema}, this code reads up to ${PATCH_SCHEMA}`);
  if (p.schema < PATCH_SCHEMA) return no('old-schema', `patch schema ${p.schema} needs readPatch (a migration)`);
  if (!isObj(p.slots) || typeof p.digest !== 'string') return no('malformed', 'slots or digest missing');
  for (const k of Object.keys(p)) if (!['schema', 'kind', 'slots', 'ledger', 'digest'].includes(k)) return no('malformed', `unknown field ${k}`);
  for (const [slot, s] of Object.entries(p.slots)) {
    if (!SLOTS.includes(slot)) return no('malformed', `unknown slot ${slot}`);
    if (!isObj(s) || !Array.isArray(s.ops) || Object.keys(s).some((k) => k !== 'ops' && k !== 'order')) return no('malformed', `slot ${slot}`);
    const seen = new Set();
    for (const o of s.ops) {
      if (!isObj(o) || typeof o.key !== 'string' || !('before' in o) || !('after' in o) || Object.keys(o).length !== 3) return no('malformed', `an op of ${slot}`);
      if (seen.has(o.key)) return no('malformed', `the key ${o.key} twice in ${slot}`); seen.add(o.key);
      if (o.before === null && o.after === null) return no('malformed', `an op of ${slot} that changes nothing`);
      for (const r of [o.before, o.after]) if (r !== null) { const bad = recordProblem(slot, o.key, r); if (bad) return no('bad-record', `${slot} ${o.key}: ${bad}`); }
    }
    if (s.order) {
      const { before, after } = s.order;
      if (!isObj(s.order) || !Array.isArray(before) || !Array.isArray(after) || ![...before, ...after].every((x) => typeof x === 'string') || new Set(before).size !== before.length || new Set(after).size !== after.length) return no('malformed', `order of ${slot}`);
    }
  }
  if (p.ledger !== undefined) {
    if (!isObj(p.ledger)) return no('malformed', 'ledger');
    for (const [w, m] of Object.entries(p.ledger)) { if (w !== 'shapes' && w !== 'rels') return no('malformed', `ledger.${w}`); if (!isObj(m) || !Object.entries(m).every(([part, l]) => part && Array.isArray(l) && l.every(posInt))) return no('malformed', `ledger.${w}`); }
  }
  if (checksum(canon(bodyOf(p))) !== p.digest) return no('bad-digest', 'the checksum does not match: the patch was changed or damaged');
  return { ok: true };
}

// ---------- applying ----------
/**
 * Apply patch `p` to content `c` (dir 'forward'), or its inverse (dir 'back'). Returns { ok: true, content, slots: [names of the slots the patch touches] } or { ok: false, reason, detail }; `c` is never changed, and nothing is returned
 * half done. reason: a checkPatch reason, 'bad-content', 'conflict' (a record or an order is not what the patch says it was: the content moved on, or this is not the state the patch was made for).
 */
export function applyPatch(c, p, dir = 'forward') {
  const chk = checkPatch(p); if (!chk.ok) return chk;
  const bad = contentProblem(c); if (bad) return { ok: false, reason: 'bad-content', detail: bad };
  const q = dir === 'back' ? invertPatch(p) : p; const out = { ...c }; const touched = [];
  for (const slot of SLOTS) {
    const s = q.slots[slot]; if (!s) continue;
    const cur = new Map(c[slot]); const keys = c[slot].map((x) => x[0]);
    for (const o of s.ops) {
      const have = cur.get(o.key);
      if (o.before === null ? have !== undefined : have === undefined || canon(have) !== canon(o.before)) return { ok: false, reason: 'conflict', detail: `${slot} ${o.key}: ${o.before === null ? 'exists already' : have === undefined ? 'is not there' : 'is not what the patch says it was'}` };
    }
    if (s.order && !sameList(s.order.before, keys)) return { ok: false, reason: 'conflict', detail: `${slot}: the order is not what the patch says it was` };
    const next = new Map(cur);
    for (const o of s.ops) { if (o.after === null) next.delete(o.key); else if (o.before !== null) next.set(o.key, clone(o.after)); }
    for (const o of s.ops) if (o.before === null) next.set(o.key, clone(o.after));
    const natural = naturalKeys(keys, s.ops);
    const want = s.order ? s.order.after : natural;
    if (want.length !== next.size || want.some((k) => !next.has(k))) return { ok: false, reason: 'malformed', detail: `${slot}: the order does not name exactly the keys that are left` };
    out[slot] = want.map((k) => [k, next.get(k)]); touched.push(slot);
  }
  const ending = contentProblem(out); if (ending) return { ok: false, reason: 'bad-content', detail: ending };
  return { ok: true, content: out, slots: touched };
}

/** What a patch touches: { slots: { <slot>: { created, replaced, deleted, reordered } }, ids: [every key], ledger: number of ids issued }. For display and audit. */
export function summarizePatch(p) {
  const slots = {}; const ids = new Set();
  for (const [slot, s] of Object.entries(p.slots)) {
    slots[slot] = { created: s.ops.filter((o) => o.before === null).length, replaced: s.ops.filter((o) => o.before !== null && o.after !== null).length, deleted: s.ops.filter((o) => o.after === null).length, reordered: !!s.order };
    for (const o of s.ops) ids.add(o.key);
  }
  const L = p.ledger ? Object.values(p.ledger).reduce((n, m) => n + Object.values(m).reduce((k, l) => k + l.length, 0), 0) : 0;
  return { slots, ids: [...ids].sort(), ledger: L };
}

// ---------- schema versions ----------
/**
 * Bring a document (a patch or a journal) of an older schema up to `current`. `migrations[n]` takes a COPY of a version-n document and returns the version n + 1 one (its `schema` set to n + 1; a patch migration also puts the new
 * checksum on it: sealPatch(body, n + 1)). Returns { ok: true, doc, from } or { ok: false, reason }: 'bad-schema', 'future-schema' (never read: a newer writer may have changed the meaning of a field), 'no-migration', 'bad-migration'.
 */
export function migrate(doc, current, migrations) {
  if (!isObj(doc) || !Number.isInteger(doc.schema) || doc.schema < 1) return { ok: false, reason: 'bad-schema' };
  if (doc.schema > current) return { ok: false, reason: 'future-schema', detail: `schema ${doc.schema}, this code reads up to ${current}` };
  let d = doc; const from = doc.schema;
  while (d.schema < current) {
    const f = migrations && migrations[d.schema]; if (typeof f !== 'function') return { ok: false, reason: 'no-migration', detail: `no migration from schema ${d.schema}` };
    let n; try { n = f(clone(d)); } catch (e) { return { ok: false, reason: 'bad-migration', detail: String(e && e.message || e) }; }
    if (!isObj(n) || n.schema !== d.schema + 1) return { ok: false, reason: 'bad-migration', detail: `migration ${d.schema} did not give schema ${d.schema + 1}` };
    d = n;
  }
  return { ok: true, doc: d, from };
}

/** A patch from outside (a stored journal, a message): current schema as it is, an older one through PATCH_MIGRATIONS (`opts.current` / `opts.migrations` exist for the tests), then checked. { ok: true, patch } or { ok: false, reason, detail }. */
export function readPatch(raw, opts = {}) {
  const cur = opts.current || PATCH_SCHEMA; const m = migrate(raw, cur, opts.migrations || PATCH_MIGRATIONS); if (!m.ok) return m;
  if (cur !== PATCH_SCHEMA) return { ok: true, patch: m.doc }; // (only the tests read another current version: the checks below are those of schema 1)
  const c = checkPatch(m.doc); return c.ok ? { ok: true, patch: m.doc } : c;
}
