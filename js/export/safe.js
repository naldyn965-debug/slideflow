// E3 export: safe failure and baseline promotion (ADR-3).
//
//   const store = createVersionStore({ adapter, keep: 3 });            adapter = a key/bytes store (createMemoryAdapter() here; the app's own storage plugs in later: see "What is not here")
//   await store.registerOriginal(bytes)                                the file as the person uploaded it: kept once, never replaced, never deleted
//   await store.promote(bytes, { checks })                             a new baseline, only with the two checks of ADR-3 passed
//   store.recoverable() / store.original() / await store.read(id) / store.list() / await store.remove(id, { actor })
//   const r = await exportSafely({ parsed, edits, store, originalBytes?, opts })     write + validate + promote in one safe step
//
// THE GUARANTEES (each one is tested, with a store that fails at every step)
//   - The original is immutable: its bytes are stored under a key that is never written twice and never deleted; a different "original" is refused; the store cannot be asked to remove it.
//   - A new version is promoted only when (1) the exported file's effective scene is equivalent to the edits' and (2) the package is intact. Anything else stops before the store is touched.
//   - A failure at ANY step of a promotion (writing the bytes, reading them back, comparing, committing the index) leaves the store exactly as it was: the last recoverable version is still the last recoverable version.
//     The index (the list of versions and which one is current) is replaced in ONE write, after the bytes of the new version are in and verified; until then the new version does not exist.
//   - The last recoverable version and the one before it are never pruned; versions are not deleted by an AI operation at all (not "needs approval": not a permitted operation).
//   - The deck being edited (`parsed`, its zip, the edit-state) is only read.
//
// WHAT IS NOT HERE. A persistent adapter (IndexedDB / Firebase Storage) is part of the storage layer (js/store, protected) and of a later phase: E3 ships the interface, a memory adapter and the tests of the
// protocol against adapters that fail. Nothing is saved to disk, to Firebase or to the browser by E3, and nothing in the UI calls any of this.
import { writePptx } from './writer.js';
import { sha256 } from './package.js';

export const VERSION_SCHEMA = 1;
const INDEX_KEY = 'index';
const keyOf = (id) => `version:${id}`;

/** A key / bytes store in memory. put() refuses a key that exists (nothing is ever overwritten by accident); replaceIndex() is the one write that replaces, and it replaces the index only. */
export function createMemoryAdapter() {
  const data = new Map(); let index = null;
  return {
    async put(key, bytes) { if (data.has(key)) throw new Error(`exists: ${key}`); data.set(key, bytes.slice()); },
    async get(key) { const b = data.get(key); if (!b) throw new Error(`missing: ${key}`); return b.slice(); },
    async has(key) { return data.has(key); },
    async delete(key) { data.delete(key); },
    async keys() { return [...data.keys()]; },
    async readIndex() { return index == null ? null : JSON.parse(index); },
    async replaceIndex(obj) { index = JSON.stringify(obj); }, // (one write: all of the new index or none of it)
  };
}

const copy = (o) => JSON.parse(JSON.stringify(o));

export function createVersionStore({ adapter, keep = 3, now = () => Date.now() } = {}) {
  if (!adapter) throw new TypeError('a version store needs an adapter');
  if (!Number.isInteger(keep) || keep < 2) throw new RangeError('keep must be at least 2 (the last recoverable version and the one before it are never pruned)');
  let index = null; let queue = Promise.resolve();
  const load = async () => { if (!index) index = (await adapter.readIndex()) || { schema: VERSION_SCHEMA, seq: 0, original: null, current: null, versions: [] }; return index; };
  const serial = (fn) => { const run = queue.then(fn, fn); queue = run.catch(() => {}); return run; }; // calls run one at a time, in order
  const view = (v) => ({ ...v });
  const api = {
    /** Keep the uploaded file. Once only: the same bytes again are fine (nothing happens), other bytes are refused. */
    registerOriginal: (bytes, meta = {}) => serial(async () => {
      const ix = await load(); const sha = await sha256(bytes);
      if (ix.original) return ix.original.sha256 === sha ? { ok: true, id: ix.original.id, existed: true } : { ok: false, reason: 'original-exists', detail: 'a different original is already kept: the original is never replaced' };
      const id = 'original'; await adapter.put(keyOf(id), bytes);
      const back = await adapter.get(keyOf(id));
      if ((await sha256(back)) !== sha) { await adapter.delete(keyOf(id)).catch(() => {}); return { ok: false, reason: 'readback', detail: 'the original could not be read back from the store' }; }
      const next = { ...copy(ix), original: { id, kind: 'original', sha256: sha, size: bytes.length, createdAt: now(), protected: true, ...meta } };
      try { await adapter.replaceIndex(next); } catch (e) { await adapter.delete(keyOf(id)).catch(() => {}); return { ok: false, reason: 'index', detail: String(e && e.message) }; }
      index = next; return { ok: true, id, existed: false };
    }),
    /**
     * A new baseline. `info.checks` must say the two checks of ADR-3 passed: { equivalent: true, intact: true }. The bytes are stored, read back and compared before the index changes; any failure leaves the store as it was.
     */
    promote: (bytes, info = {}) => serial(async () => {
      const ix = await load(); const c = info.checks || {};
      if (!ix.original) return { ok: false, reason: 'no-original', detail: 'register the original before promoting a version' };
      if (c.equivalent !== true || c.intact !== true) return { ok: false, reason: 'not-promotable', detail: 'a version is promoted only when the effective scene is equivalent and the package is intact' };
      const sha = await sha256(bytes); const id = `v${ix.seq + 1}`; const key = keyOf(id);
      try {
        await adapter.put(key, bytes);
        if ((await sha256(await adapter.get(key))) !== sha) throw new Error('the stored bytes are not the bytes written');
        const v = { id, kind: 'baseline', sha256: sha, size: bytes.length, createdAt: now(), parent: ix.current || ix.original.id, protected: false, ...(info.meta || {}) };
        const next = { ...copy(ix), seq: ix.seq + 1, current: id, versions: [...ix.versions, v] };
        await adapter.replaceIndex(next); index = next;
      } catch (e) { await adapter.delete(key).catch(() => {}); return { ok: false, reason: 'store-failed', detail: String(e && e.message) }; } // (the index was not replaced: nothing of the new version exists)
      // keep the newest `keep` baselines; never the original, the current one or the one before it
      const cur = index; const protectedIds = new Set([cur.current, ...cur.versions.slice(-2).map((v) => v.id)]); const drop = [];
      for (const v of cur.versions.slice(0, Math.max(0, cur.versions.length - keep))) if (!protectedIds.has(v.id)) drop.push(v.id);
      if (drop.length) { const next = { ...copy(cur), versions: cur.versions.filter((v) => !drop.includes(v.id)) }; try { await adapter.replaceIndex(next); index = next; for (const d of drop) await adapter.delete(keyOf(d)).catch(() => {}); } catch { /* pruning is best effort: the versions simply stay */ } }
      return { ok: true, id, sha256: sha };
    }),
    /** Remove a version. An AI operation can never do it; nobody can remove the original or the last recoverable version. */
    remove: (id, { actor = 'user' } = {}) => serial(async () => {
      const ix = await load();
      if (actor === 'ai') return { ok: false, reason: 'ai-cannot-delete', detail: 'deleting a version is not an operation an AI may perform (ADR-3)' };
      if (id === 'original' || (ix.original && ix.original.id === id)) return { ok: false, reason: 'protected', detail: 'the original is never deleted' };
      if (id === ix.current) return { ok: false, reason: 'protected', detail: 'the last recoverable version is never deleted' };
      if (!ix.versions.some((v) => v.id === id)) return { ok: false, reason: 'unknown-version' };
      const next = { ...copy(ix), versions: ix.versions.filter((v) => v.id !== id) };
      try { await adapter.replaceIndex(next); } catch (e) { return { ok: false, reason: 'index', detail: String(e && e.message) }; }
      index = next; await adapter.delete(keyOf(id)).catch(() => {}); return { ok: true };
    }),
    list: () => (index ? [index.original, ...index.versions].filter(Boolean).map(view) : []),
    original: () => (index && index.original ? view(index.original) : null),
    recoverable: () => (index && index.current ? view(index.versions.find((v) => v.id === index.current)) : null),
    /** The bytes of a version, verified against its recorded digest. */
    read: async (id) => { const ix = await load(); const v = id === 'original' ? ix.original : ix.versions.find((x) => x.id === id); if (!v) return null; const b = await adapter.get(keyOf(v.id)); if ((await sha256(b)) !== v.sha256) throw new Error(`version ${id} does not match its recorded digest`); return b; },
    ready: async () => { await load(); return api; },
  };
  return api;
}

/**
 * Write the deck, validate the result and promote it, as one safe step.
 *   -> { ok, stage: 'precondition' | 'write' | 'promote' | 'done', version?, bytes?, write (the writePptx result), findings }
 * `originalBytes` (the file as uploaded) is registered as the immutable original the first time; without it nothing is registered and promotion is refused (there would be no original to go back to).
 * opts: { promote: true (false = write and validate only), approveReferences, meta, ...writePptx options }.
 */
export async function exportSafely({ parsed, edits, store, originalBytes = null, opts = {} }) {
  const out = { ok: false, stage: 'precondition', findings: [], write: null, version: null, bytes: null };
  await store.ready();
  if (originalBytes) {
    const reg = await store.registerOriginal(originalBytes);
    if (!reg.ok) { out.findings.push({ level: 'error', code: reg.reason, message: reg.detail || reg.reason }); return out; }
  }
  const promote = opts.promote !== false;
  if (promote && !store.original()) { out.findings.push({ level: 'error', code: 'no-original', message: 'the original file is not kept: pass originalBytes the first time, or export with promote: false' }); return out; }
  out.stage = 'write';
  const w = await writePptx(parsed, edits, opts); out.write = w; out.findings.push(...w.findings);
  if (!w.ok) return out; // (the store has not been touched)
  if (!promote) { out.ok = true; out.stage = 'done'; out.bytes = w.bytes; return out; }
  out.stage = 'promote';
  const names = Object.fromEntries((w.validation.checks || []).map((c) => [c.name, c.ok]));
  const intact = ['archive-opens', 'same-entries', 'content-types-unchanged', 'unchanged-bytes', 'changed-parts-expected', 'xml-wellformed', 'relationships', 'shape-ids'].every((n) => names[n] === true);
  const equivalent = names['effective-equivalence'] === true && !!w.equivalence && w.equivalence.ok === true;
  const p = await store.promote(w.bytes, { checks: { equivalent, intact }, meta: { sha256: w.sha256, changedParts: w.parts.changed.length, ...(opts.meta || {}) } });
  if (!p.ok) { out.findings.push({ level: 'error', code: p.reason, message: p.detail || p.reason }); return out; }
  out.ok = true; out.stage = 'done'; out.version = p.id; out.bytes = w.bytes;
  return out;
}
