// Identity (E1, ADR-2). Pure functions and plain data: no DOM, no I/O, no imports. Nothing here changes a file, a scene or an edit record.
//
// 1. ELEMENT IDS. An element id is `<part>#<cNvPr id>` for an element that has an id in the file (what scene.js has always produced), with `~k` appended
//    when the file repeats an id (made unique, flagged `idIssue`), or `<part>@<path>` for an element the file gives no id. An element made in the preview
//    takes the next free number on its slide part. Ids of the file are never renumbered; ids of the preview are made by the ledger below.
//
// 2. THE LEDGER (non-reusable ids). The edit-state used to give a new element "the highest id of the slide + 1". When the element with the highest id was removed
//    (removeAdded, undo, clear), the next new element got the same id again: a reference to the removed element (a log entry, a connector, an AI instruction)
//    then pointed at a different element. The ledger remembers every number ever issued on every slide part, for the whole life of the open deck, and a new number is always
//    above the highest of them and above every id of the file. It is never rolled back: Undo / Redo, removal and clear() do not give a number back. Relationship ids (rIdN) of
//    copies follow the same rule. The ledger is plain data (snapshot()), so a later phase can keep it with the deck.
//
// 3. THE MANIFEST (best-effort identity continuity). buildManifest() lists every live element of a deck with its id and a fingerprint that does not depend on where it is
//    (kind, tag, name, placeholder, geometry, the start of its text). matchIdentity() takes an older manifest and the elements of a deck that was written and read back
//    and says which old id is which element now: first by id, then by fingerprint where it is unique, in order where several are alike. What cannot be matched with
//    confidence is REPORTED (missing / appeared / ambiguous), never guessed.

export const IDENTITY_SCHEMA = 1;

export const makeId = (part, xmlId) => `${part}#${xmlId}`;

/** Split an element id: { kind: 'xml', part, xmlId, suffix } for `part#12` / `part#12~2`, { kind: 'path', part, path } for `part@0/3`, or null. */
export function parseId(id) {
  if (typeof id !== 'string') return null;
  let m = /^([^#@]+)#(\d+)(.*)$/.exec(id); if (m) return { kind: 'xml', part: m[1], xmlId: Number(m[2]), suffix: m[3] };
  m = /^([^#@]+)@(.+)$/.exec(id); if (m) return { kind: 'path', part: m[1], path: m[2] };
  return null;
}

const posInt = (n) => Number.isInteger(n) && n >= 1 && n <= 2147483647;

/**
 * The ledger of issued numbers: shape ids (cNvPr) and relationship ids (rIdN), per slide part. Monotonic: there is no way to take a number back.
 * `seed` = a snapshot() (checked: a bad snapshot throws, it is never half-read).
 */
export function createIdLedger(seed) {
  const shapes = new Map(); const rels = new Map(); // part -> Set<number>
  const set = (m, part) => { let s = m.get(part); if (!s) { s = new Set(); m.set(part, s); } return s; };
  const top = (m, part) => { const s = m.get(part); let t = 0; if (s) for (const n of s) if (n > t) t = n; return t; };
  const take = (m, part, n) => { if (typeof part !== 'string' || !part) throw new TypeError('part must be a non-empty string'); if (!posInt(n)) throw new RangeError(`not an id number: ${n}`); set(m, part).add(n); return n; };
  const api = {
    /** Record that shape id `n` was issued on `part`. */
    issue: (part, n) => take(shapes, part, n),
    /** The first number a new shape may take: above `floor` (the ids the slide has now), above every number ever issued on the part. Issues nothing. */
    next: (part, floor = 0) => Math.max(Number.isFinite(floor) ? floor : 0, top(shapes, part), 0) + 1,
    high: (part) => top(shapes, part),
    wasIssued: (part, n) => !!(shapes.get(part) && shapes.get(part).has(n)),
    issueRel: (part, n) => take(rels, part, n),
    nextRel: (part, floor = 0) => Math.max(Number.isFinite(floor) ? floor : 0, top(rels, part), 0) + 1,
    relHigh: (part) => top(rels, part),
    /** Plain data, sorted, JSON-safe: { schema, shapes: { part: [n...] }, rels: { part: [n...] } }. */
    snapshot() {
      const dump = (m) => Object.fromEntries([...m.entries()].sort((a, b) => (a[0] < b[0] ? -1 : 1)).map(([p, s]) => [p, [...s].sort((a, b) => a - b)]));
      return { schema: IDENTITY_SCHEMA, shapes: dump(shapes), rels: dump(rels) };
    },
  };
  if (seed != null) {
    if (typeof seed !== 'object' || seed.schema !== IDENTITY_SCHEMA || typeof seed.shapes !== 'object' || typeof seed.rels !== 'object') throw new TypeError('not an id ledger snapshot');
    for (const [p, list] of Object.entries(seed.shapes)) { if (!Array.isArray(list)) throw new TypeError('bad ledger snapshot'); for (const n of list) take(shapes, p, n); }
    for (const [p, list] of Object.entries(seed.rels)) { if (!Array.isArray(list)) throw new TypeError('bad ledger snapshot'); for (const n of list) take(rels, p, n); }
  }
  return api;
}

// ---------- fingerprint and manifest ----------
const fnv = (s) => { let h = 0x811c9dc5; for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 0x01000193) >>> 0; } return h.toString(16).padStart(8, '0'); };
const norm = (s) => String(s == null ? '' : s).replace(/\s+/g, ' ').trim().slice(0, 60);

/**
 * What an element IS, apart from where it is and how it looks after an edit: { key, hash }. `e` = a scene element or an effective element (anything with kind, tag, name,
 * ph, geom, text). Position, size, rotation and style are left out on purpose (an edit changes them); the text is in by its first characters (so two boxes that differ only in text differ).
 */
export function elementFingerprint(e) {
  const ph = e && e.ph ? `${e.ph.type || ''}:${e.ph.idx == null ? '' : e.ph.idx}` : '';
  const runs = e && e.text && Array.isArray(e.text.paras) ? e.text.paras.flatMap((p) => (p.runs || []).filter((r) => !r.br).map((r) => r.text)) : [];
  const key = [e && e.kind, e && e.tag, norm(e && e.name), ph, e && e.geom || '', norm(runs.join(' '))].join('|');
  return { key, hash: fnv(key) };
}

/**
 * `entries` = [{ id, part, origin, kind, tag, name, parentId, fp }] in document order (origin: 'file' | 'added' | 'clone'); `meta` = free plain data about the deck.
 * Returns plain data that can be stored (JSON).
 */
export function buildManifest(entries, meta = {}) {
  const list = entries.map((x, order) => ({ id: x.id, part: x.part, xmlId: (parseId(x.id) || {}).xmlId ?? null, origin: x.origin, kind: x.kind, tag: x.tag, name: x.name || '', parentId: x.parentId || null, fp: x.fp, order }));
  return { schema: IDENTITY_SCHEMA, kind: 'sf-identity-manifest', meta: { ...meta }, count: list.length, entries: list };
}

/**
 * Best-effort continuity: which element of `current` ([{ id, part, kind, tag, name, fp, ... }], document order) is which entry of `manifest`.
 * Returns { matched: [{ from, to, by: 'id' | 'fingerprint' | 'fingerprint-order', drift }], missing: [old ids], appeared: [new ids], ambiguous: [{ fp, from, to }] }.
 * `drift` is true when the id matched but the fingerprint no longer does (the element was edited or another element took the id: the caller decides). Nothing is guessed: an old id that no
 * new element claims with confidence is `missing`, a new element nobody claims is `appeared`; groups of alike elements of unequal size are `ambiguous`.
 */
export function matchIdentity(manifest, current) {
  if (!manifest || manifest.kind !== 'sf-identity-manifest' || manifest.schema !== IDENTITY_SCHEMA || !Array.isArray(manifest.entries)) throw new TypeError('not an identity manifest');
  const oldBy = new Map(manifest.entries.map((x) => [x.id, x]));
  const newBy = new Map(current.map((x) => [x.id, x]));
  const matched = []; const usedOld = new Set(); const usedNew = new Set();
  for (const o of manifest.entries) {
    const n = newBy.get(o.id);
    if (n && n.part === o.part && n.kind === o.kind) { matched.push({ from: o.id, to: n.id, by: 'id', drift: !!(o.fp && n.fp && o.fp.hash !== n.fp.hash) }); usedOld.add(o.id); usedNew.add(n.id); }
  }
  const restOld = manifest.entries.filter((o) => !usedOld.has(o.id)); const restNew = current.filter((n) => !usedNew.has(n.id));
  const group = (list) => { const m = new Map(); for (const x of list) { const k = `${x.part}\u0000${x.fp && x.fp.hash}`; if (!m.has(k)) m.set(k, []); m.get(k).push(x); } return m; };
  const go = group(restOld); const gn = group(restNew); const ambiguous = [];
  for (const [k, os] of go) {
    const ns = gn.get(k) || [];
    if (!ns.length) continue;
    if (os.length === 1 && ns.length === 1) { matched.push({ from: os[0].id, to: ns[0].id, by: 'fingerprint', drift: false }); usedOld.add(os[0].id); usedNew.add(ns[0].id); }
    else if (os.length === ns.length) { os.forEach((o, i) => { matched.push({ from: o.id, to: ns[i].id, by: 'fingerprint-order', drift: false }); usedOld.add(o.id); usedNew.add(ns[i].id); }); }
    else ambiguous.push({ fp: os[0].fp.key, from: os.map((x) => x.id), to: ns.map((x) => x.id) });
  }
  const amb = new Set(ambiguous.flatMap((a) => [...a.from, ...a.to]));
  return {
    matched,
    missing: manifest.entries.filter((o) => !usedOld.has(o.id) && !amb.has(o.id)).map((o) => o.id),
    appeared: current.filter((n) => !usedNew.has(n.id) && !amb.has(n.id)).map((n) => n.id),
    ambiguous,
  };
}
