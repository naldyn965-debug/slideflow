// Native N2: deleting ORIGINAL PPTX elements (read-only analysis). Two pure functions, no state, nothing written anywhere:
//   planDelete(scene, id, gone)       what one deletion covers: the element, everything inside it, and every group / alternate-content wrapper it leaves empty
//   referenceReport(scene, goneIds)   what the file still says about the deleted elements: connector ends, animation targets, relationship ids
// The PPTX XML, the parsed documents and the Scene Model are only READ. The edit-state (js/model/edit-state.js) keeps the result as its `deleted` records; the XML is never changed, so a deletion is
// temporary (it lives and dies with the open preview) and a scene built again from the file gives the same ids; a later export decides what to write from these records and from referenceReport().
//
// WHAT A DELETION COVERS
//   - the element itself ('target'). A leaf (shape, picture, line, table, chart, SmartArt, OLE, unknown graphic frame, content part, anything the walker placed) must be drawn on the slide
//     (not the other branch of mc:AlternateContent) and placed (it has a position); a group or an alternate-content wrapper can be deleted as a whole (the page cannot select one, the model can).
//   - everything inside it ('descendant'): the children of a group, every branch of an alternate-content wrapper, through any depth.
//   - every container it leaves EMPTY ('emptied'): a group (or alternate-content wrapper) none of whose drawn children is left is deleted too, and so on upwards, as PowerPoint removes a group whose last
//     child was deleted. Without this a deleted last child would leave an empty <p:grpSp> behind. A group that still has a child is kept as it is (its own frame is not recomputed here).
//   - never: master / layout shapes (template parts, not slide content), elements that are not drawn, elements without a position, the elements made in the preview (they are removed by removeAdded).
//
// WHAT STAYS DANGLING (referenceReport; computed from the file, so it can never be stale: it is a function of the set of deleted ids)
//   connectors      a kept connector whose start / end names (a:stCxn / a:endCxn, by shape id) a deleted shape. PowerPoint keeps the line and drops the connection.
//   animations      <p:spTgt>, <p:bldP>, <p:bldGraphic>, <p:bldOleChart>, <p:bldDgm> of the slide's timing that name a deleted shape by `spid`.
//   rels            relationship ids (r:embed, r:link, r:id, r:dm ... of a picture, chart, diagram, OLE object, media, hyperlink or custom data) used by deleted elements: the slide's relationship (and the part
//                   behind it) is orphaned once nothing else uses it. `shared: true` = a kept element uses the same rId too: it must stay.
//   `shared` on a connector / animation entry = another KEPT element has the same shape id (a duplicate id in the file, or the twin copy in the other branch of mc:AlternateContent): the id does not name
//   the deleted element alone, so an exporter must not drop the reference on the strength of the id.
import { kid, desc } from '../pptx/parser.js';

const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const ANIM = ['spTgt', 'bldP', 'bldGraphic', 'bldOleChart', 'bldDgm']; // nodes of p:timing that name a shape by its id (`spid`)

/** A group or an alternate-content wrapper: an element that only holds others. */
export const isContainer = (e) => !!e && (e.kind === 'group' || e.kind === 'alt');

/**
 * What deleting `id` covers on this slide. `gone` = ids already deleted (a Set): they count as missing when a group is checked for being empty, and they are never planned again.
 * Returns { ok: true, id, ids: [{ id, role }] } (the target first, then what is inside it in document order, then each emptied container with what is inside it that is not covered yet, innermost container first;
 * role = 'target' | 'descendant' | 'emptied') or { ok: false, reason } with nothing changed: 'unknown' (not in the scene), 'not-slide' (a master / layout shape), 'already' (deleted before),
 * 'not-drawn' (the undrawn branch of alternate content: it goes with its wrapper), 'unplaced' (no position: not drawn, not selectable).
 */
export function planDelete(scene, id, gone = new Set()) {
  const e = scene && scene.byId ? scene.byId.get(id) : null;
  if (!e) return { ok: false, reason: 'unknown' };
  if (e.origin !== 'slide') return { ok: false, reason: 'not-slide' };
  if (gone.has(id)) return { ok: false, reason: 'already' };
  if (!isContainer(e)) {
    if (!e.rendered) return { ok: false, reason: 'not-drawn' };
    if (!e.world) return { ok: false, reason: 'unplaced' };
  }
  const ids = []; const seen = new Set();
  const cover = (x, role) => {
    if (seen.has(x.id)) return;
    seen.add(x.id); ids.push({ id: x.id, role });
    for (const c of x.childIds || []) { const k = scene.byId.get(c); if (k) cover(k, 'descendant'); }
  };
  cover(e, 'target');
  let cur = e;
  for (;;) {
    const p = cur.parentId ? scene.byId.get(cur.parentId) : null;
    if (!p || !isContainer(p) || p.origin !== 'slide') break;
    // the container is empty once every child that is DRAWN is covered or deleted already (the other branch of alternate content is not drawn: it does not keep its wrapper alive)
    const live = (p.childIds || []).map((k) => scene.byId.get(k)).filter((k) => k && k.rendered && !seen.has(k.id) && !gone.has(k.id));
    if (live.length) break;
    cover(p, 'emptied');
    cur = p;
  }
  return { ok: true, id, ids };
}

/** Every relationship id (an attribute in the relationships namespace) in an element's own XML: a leaf's whole subtree, a group's own properties only (its children are elements of their own). */
function ownRids(e) {
  const out = new Set();
  const scan = (root) => { for (const n of [root, ...root.getElementsByTagName('*')]) for (const a of n.attributes) if (a.namespaceURI === NS_R && a.value) out.add(a.value); };
  if (e.kind === 'alt' || !e.el) return out;
  if (e.kind === 'group') { for (const k of e.el.children) if (k.localName === 'nvGrpSpPr' || k.localName === 'grpSpPr') scan(k); } else scan(e.el);
  return out;
}

/**
 * What the file still says about the elements of the slide in `goneIds` (a Set of scene ids, all deleted): { connectors, animations, rels }, see the header. Reads the scene and its XML only.
 *   connectors  [{ connector, end: 'start' | 'end', idx, target, xmlId, shared }]   connector = the kept connector's scene id, target = the deleted element's scene id
 *   animations  [{ kind, spid, target, shared }]
 *   rels        [{ rid, kind, target, external, missing, owners: [scene ids], shared }]   kind / target / external from the slide's relationships; missing = the file has no such relationship
 */
export function referenceReport(scene, goneIds) {
  const out = { connectors: [], animations: [], rels: [] };
  if (!scene || !scene.all || !goneIds || !goneIds.size) return out;
  const els = scene.all.filter((e) => e.origin === 'slide');
  const byXml = new Map(); // shape id (as the file writes it) -> { gone: [element], kept: [element] }
  for (const e of els) {
    if (e.xmlId == null || e.xmlId === '') continue;
    const b = byXml.get(e.xmlId) || { gone: [], kept: [] };
    (goneIds.has(e.id) ? b.gone : b.kept).push(e); byXml.set(e.xmlId, b);
  }
  for (const c of els) {
    if (c.tag !== 'cxnSp' || goneIds.has(c.id) || !c.el) continue;
    const cnv = kid(kid(c.el, 'nvCxnSpPr'), 'cNvCxnSpPr');
    for (const [end, tag] of [['start', 'stCxn'], ['end', 'endCxn']]) {
      const n = cnv && kid(cnv, tag); if (!n) continue;
      const x = n.getAttribute('id'); const b = byXml.get(x);
      if (b && b.gone.length) out.connectors.push({ connector: c.id, end, idx: Number(n.getAttribute('idx')) || 0, target: b.gone[0].id, xmlId: x, shared: b.kept.length > 0 });
    }
  }
  if (scene.doc) {
    for (const tag of ANIM) for (const n of desc(scene.doc, tag)) {
      const s = n.getAttribute('spid'); const b = s != null ? byXml.get(s) : null;
      if (b && b.gone.length) out.animations.push({ kind: tag, spid: s, target: b.gone[0].id, shared: b.kept.length > 0 });
    }
  }
  const keptRids = new Set(); for (const e of els) if (!goneIds.has(e.id)) for (const r of ownRids(e)) keptRids.add(r);
  const rows = new Map();
  for (const e of els) {
    if (!goneIds.has(e.id)) continue;
    for (const rid of ownRids(e)) {
      let r = rows.get(rid);
      if (!r) { const rel = scene.rels && scene.rels.get ? scene.rels.get(rid) : null; r = { rid, kind: rel ? rel.kind : null, target: rel ? rel.target : null, external: rel ? !!rel.external : false, missing: !rel, owners: [], shared: keptRids.has(rid) }; rows.set(rid, r); }
      r.owners.push(e.id);
    }
  }
  out.rels = [...rows.values()];
  return out;
}
