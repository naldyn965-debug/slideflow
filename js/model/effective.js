// Effective Document State (E1, ADR-1 / ADR-2 / ADR-3).
//
// ONE answer to "what does this deck look like now?": the untouched file (parsed documents, scene model) with every committed edit of the edit-state applied, as plain,
// frozen data. Rendering, the panels, headless / AI operations and a later export all READ this; none of them composes the file and the edits by itself. It never writes:
// the parsed documents, the scene model, the XML and the edit-state are only read (an element's `el` node is not part of the result), so the original file stays exactly what it was
// and what the editor does not understand (unknown elements, unplaced elements, their relationships) is carried as it is, with its `support` and `reasons`.
//
//   effectiveDocument(parsed, edits)  -> { schema, version, ids, slides: [{ index, part, width, height, elements, removed, counts }], index }
//       elements = the live elements of the slide, bottom to top (z); `removed` = the deleted ones (records of the edit-state, they stay named so their ids stay taken).
//       An element: { id, xmlId, part, slideIndex, origin: 'file' | 'added' | 'clone', kind, tag, name, hidden, idIssue, parentId, childIds, z, placeholder, geom, frame, box, bounds,
//                     text, plain, style, edited: { moved, resized, rotated, text, style }, support, reasons }.
//         frame  = the element's own <a:off> / <a:ext> and rotation as the file would hold them after the edits (EMU, in its parent's space) or null (inherited / unplaced);
//         box    = where it is drawn on the slide, after the edits (EMU, slide space): centre, size, rotation; bounds = the axis-aligned box of it.
//   effectiveSignature(doc)           -> a short fingerprint of everything above (equal content = equal signature), for ADR-3 "effective-scene equivalence" checks.
//   diffEffective(a, b)               -> { added, removed, modified: [{ id, fields }], slidesTouched, counts } exactly what differs between two states (the numbers ADR-8 counts).
//   effectiveManifest(doc)            -> the identity manifest of identity.js for this state (ADR-2).
//   sceneInputs(edits, part)          -> the three records the scene is built with: the ONE place that says which edit records shape a scene. (The state resolves the scene as the renderer does: resolve.js.)
//   openDocument(parsed)              -> { parsed, edits, effective() } for headless callers (no DOM beyond what parsing needs).
//
// The result is cached per edit-state and content version: the same content gives the same (frozen) object, a change of the content gives a new one.
import { buildScene } from './scene.js';
import { resolveScene } from './resolve.js'; // (attaches the resolved text and style to the elements of a scene, as the renderer does before it draws)
import { editStateOf } from './edit-state.js';
import { elementFingerprint, buildManifest, parseId } from './identity.js';

export const EFFECTIVE_SCHEMA = 1;
const E = 12700; // EMU per point: slide deltas and resized frames of the edit-state are in points

/** The records a scene is built with. js/ui/rendered.js builds its scenes with exactly these (tests/e1-identity.mjs checks that it still does). */
export function sceneInputs(edits, part) { return { added: edits.addedFor(part), deleted: edits.deletedFor(part), rotations: edits.rotationsFor(part) }; }

const plain = (v) => (v === undefined ? null : JSON.parse(JSON.stringify(v))); // data only: nothing of the scene or of a DOM node is shared with the result
const deepFreeze = (o) => { if (o && typeof o === 'object' && !Object.isFrozen(o)) { Object.freeze(o); for (const k of Object.keys(o)) deepFreeze(o[k]); } return o; };
const plainText = (t) => (t && Array.isArray(t.paras) ? t.paras.map((p) => (p.runs || []).map((r) => (r.br ? '\n' : r.text || '')).join('')).join('\n') : null);

function boundsOf(b) {
  const t = ((b.rot || 0) * Math.PI) / 180; const bw = Math.abs(b.w * Math.cos(t)) + Math.abs(b.h * Math.sin(t)); const bh = Math.abs(b.w * Math.sin(t)) + Math.abs(b.h * Math.cos(t));
  return { x: b.cx - bw / 2, y: b.cy - bh / 2, w: bw, h: bh };
}

function elementOf(e, scene, edits, zOver, by) {
  const id = e.id;
  const m = edits.get(id); const r = edits.getResize(id); const f = edits.frame(id);
  let origin = 'file'; for (let n = e; n; n = n.parentId ? by.get(n.parentId) : null) if (n.added) { origin = n.added === 'clone' || n.kind === 'clone' ? 'clone' : 'added'; break; }
  const xf = e.xfrm ? { x: f ? f.x : e.xfrm.x, y: f ? f.y : e.xfrm.y, w: f && f.w != null ? f.w : e.xfrm.w, h: f && f.h != null ? f.h : e.xfrm.h, rot: e.xfrm.rot || 0, flipH: !!e.xfrm.flipH, flipV: !!e.xfrm.flipV } : null;
  const W = e.world;
  const box = W && Number.isFinite(W.cx) && Number.isFinite(W.cy)
    ? { cx: W.cx + E * ((m ? m.slideDelta.dx : 0) + (r ? r.slideFrame.tx : 0)), cy: W.cy + E * ((m ? m.slideDelta.dy : 0) + (r ? r.slideFrame.ty : 0)), w: r ? r.slideFrame.w * E : W.w, h: r ? r.slideFrame.h * E : W.h, rot: W.rot || 0, flipX: !!W.flipX }
    : null;
  const styled = e.text ? edits.effectiveStyledText(e) : null;
  const p = parseId(id);
  return {
    id, xmlId: p && p.kind === 'xml' ? p.xmlId : (e.xmlId != null && e.xmlId !== '' ? Number(e.xmlId) : null), part: scene.part, slideIndex: scene.index, origin,
    kind: e.kind, tag: e.tag, name: e.name || '', hidden: !!e.hidden, idIssue: e.idIssue || null, parentId: e.parentId || null,
    childIds: (e.childIds || []).filter((k) => { const c = by.get(k); return c && !c.deleted; }), z: zOver.has(id) ? zOver.get(id) : e.z,
    placeholder: e.ph ? plain({ type: e.ph.type, idx: e.ph.idx }) : null, geom: e.geom || null,
    frame: xf, box, bounds: box ? boundsOf(box) : null,
    text: plain(styled), plain: plainText(styled), style: e.kind === 'shape' || e.kind === 'line' || e.style ? plain(edits.effectiveStyle(e)) : null,
    edited: { moved: !!m, resized: !!r, rotated: edits.hasRotation(id), text: edits.hasText(id), style: edits.hasStyle(id) },
    support: e.support == null ? null : plain(e.support), reasons: e.reasons ? plain(e.reasons) : [],
  };
}

const cache = new WeakMap();
/** The effective state of the whole deck for the current content of `edits` (default: the deck's own edit-state). */
export async function effectiveDocument(parsed, edits = editStateOf(parsed), opts = {}) {
  const hit = cache.get(edits);
  if (hit && hit.parsed === parsed && hit.version === edits.version && !opts.fresh) return hit.doc;
  const version = edits.version; const slides = []; const index = {};
  for (let i = 0; i < parsed.slides.length; i++) {
    const part = parsed.slides[i].part;
    const scene = await buildScene(parsed, i, sceneInputs(edits, part)); await resolveScene(scene); // (reads the XML, writes only into this scene object)
    const zOver = edits.layerZ(scene);
    const live = scene.all.filter((e) => e.origin === 'slide' && !e.deleted);
    const elements = live.map((e) => elementOf(e, scene, edits, zOver, scene.byId));
    const order = elements.map((el, k) => [el, k]).sort((a, b) => (a[0].z - b[0].z) || (a[1] - b[1])).map((x) => x[0]);
    const removed = edits.deletedFor(part).map((r) => plain({ id: r.id, role: r.role, cause: r.cause, kind: r.kind, tag: r.tag, name: r.name, parentId: r.parentId }));
    order.forEach((el, k) => { index[el.id] = [i, k]; });
    slides.push({ index: i, part, width: scene.width, height: scene.height, elements: order, removed,
      counts: { live: order.length, removed: removed.length, added: order.filter((x) => x.origin !== 'file').length, unplaced: scene.unplaced ? scene.unplaced.length : 0, unsupported: order.filter((x) => x.kind === 'unknown').length } });
  }
  const doc = deepFreeze({ schema: EFFECTIVE_SCHEMA, version, ids: edits.idLedger(), slides, index });
  if (!opts.fresh) cache.set(edits, { parsed, version, doc });
  return doc;
}

/** One element of the state by id, or null. */
export function getEffective(doc, id) { const at = doc.index[id]; return at ? doc.slides[at[0]].elements[at[1]] : null; }

const fnv = (s, seed) => { let h = seed >>> 0; for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 0x01000193) >>> 0; } return h.toString(16).padStart(8, '0'); };
const content = (doc) => JSON.stringify(doc.slides.map((s) => [s.index, s.part, s.width, s.height, s.elements, s.removed]));
/** Equal content, equal signature: the effective elements and the removed ones of every slide (not the content version, not the ledger). 16 hex digits; diffEffective says WHAT differs. */
export function effectiveSignature(doc) { const c = content(doc); return fnv(c, 0x811c9dc5) + fnv(c.split('').reverse().join(''), 0x1b873593); }

const FIELDS = ['origin', 'kind', 'tag', 'name', 'hidden', 'parentId', 'childIds', 'z', 'placeholder', 'geom', 'frame', 'box', 'text', 'style'];
/** What differs between two states of the same deck: ids added / removed (live elements), elements whose fields changed, the slides touched, and the counts ADR-8 uses. */
export function diffEffective(a, b) {
  const A = new Map(); const B = new Map();
  for (const s of a.slides) for (const e of s.elements) A.set(e.id, e);
  for (const s of b.slides) for (const e of s.elements) B.set(e.id, e);
  const added = [...B.keys()].filter((k) => !A.has(k)); const removed = [...A.keys()].filter((k) => !B.has(k)); const modified = []; const touched = new Set();
  for (const [id, x] of A) { const y = B.get(id); if (!y) continue; const fields = FIELDS.filter((f) => JSON.stringify(x[f]) !== JSON.stringify(y[f])); if (fields.length) { modified.push({ id, fields }); touched.add(y.slideIndex); } }
  for (const id of added) touched.add(B.get(id).slideIndex); for (const id of removed) touched.add(A.get(id).slideIndex);
  return { added, removed, modified, slidesTouched: [...touched].sort((x, y) => x - y), counts: { added: added.length, removed: removed.length, modified: modified.length, modifiedExisting: modified.filter((m) => A.get(m.id).origin === 'file').length, slides: touched.size } };
}

/** The identity manifest (ADR-2) of this state: every live element with its id and a fingerprint that does not move when the element is moved or resized. */
export function effectiveManifest(doc, meta = {}) {
  const entries = doc.slides.flatMap((s) => s.elements.map((e) => ({ id: e.id, part: e.part, origin: e.origin, kind: e.kind, tag: e.tag, name: e.name, parentId: e.parentId, fp: elementFingerprint({ kind: e.kind, tag: e.tag, name: e.name, ph: e.placeholder, geom: e.geom, text: e.text }) })));
  return buildManifest(entries, { effectiveSchema: doc.schema, signature: effectiveSignature(doc), ...meta });
}

/** The entries of a state in the shape matchIdentity() takes (for matching an older manifest against a deck read back from a file). */
export function manifestEntries(doc) { return effectiveManifest(doc).entries; }

/** A headless handle on a deck: the edit-state to write through (its commit methods) and the effective state to read. */
export function openDocument(parsed, edits = editStateOf(parsed)) { return { parsed, edits, effective: (opts) => effectiveDocument(parsed, edits, opts) }; }
