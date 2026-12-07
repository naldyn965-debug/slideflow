// Native N4: duplicating ORIGINAL PPTX elements (and the copies made of them) in the preview. Two functions, no state; the PPTX XML, the parsed documents and the scene are only READ:
//   planDuplicate(scene, id, ctx)      what one duplication would copy and whether it is allowed, without doing it
//   buildClone(scene, plan, opts)      the copy itself: a detached XML subtree (serialised) with fresh shape ids, fresh relationship ids and the new frame, plus what it dropped
// The edit-state (js/model/edit-state.js, duplicateNative) keeps the result as ONE record of the elements made in the preview ({ kind: 'clone', xml, ids, rels }): js/model/textbox.js turns it into a detached element each time the
// slide's scene is built, so the copy is walked, resolved, drawn, selected, moved, resized, styled, ordered and deleted like any other element, and the file is never changed (a later export reads the records).
//
// WHAT IS COPIED (the UNIT)
//   - The element, or, when it is the ONLY child of a group (design tools wrap every picture in a group of its own; a group cannot be selected on the slide), that wrapper group (arrangeUnit, the rule of Native N3),
//     so the structure of a wrapped picture is copied with it. A group chosen on the Layers panel is copied as a whole, children and nested groups included, in the order they have now.
//   - Everything that is still there: an element deleted in the preview is left out (a group never gets it back). Hidden elements keep their `hidden`.
//   - The unit at the slide's own level keeps its own <a:xfrm> (rotation, flips, child space) and only its position (and size, when it was resized in the preview) changes. A unit that sits INSIDE another group is
//     copied out to the slide's own level with the frame it is drawn with (its world frame): the picture is the same, it just no longer belongs to the outer group.
//   - What is added to the copy: a fresh `id` on every shape (above every id of the slide, the copies made earlier included), a fresh relationship id for every relationship the copy uses (a picture, a picture fill, a
//     hyperlink: the same part behind it, its own entry: nothing is shared by id), and the shape ids that a connector inside the copy names are mapped to the copy's ids. A connection to a shape OUTSIDE the copy is dropped
//     (the connector stays where it is, unattached), because a copy must never be attached to the original's shape. a16:creationId (a GUID that identifies one shape) is not copied.
// REFUSED (a reason, and NOTHING changes): 'no-slide', 'unknown', 'not-slide' (master / layout), 'deleted', 'hidden', 'not-drawn', 'unplaced', 'alternate-content' (the unit or something in it is mc:AlternateContent, or
//   it is inside it: two versions of one element), 'unsupported-kind' (table, chart, SmartArt, embedded object, content part, unrecognised element: not copied), 'no-transform' (a group with no position of its own),
//   'sheared' (a unit inside a group that is scaled unevenly AND rotated: its world frame is skewed, a copy outside the group could not look the same), 'group-fill' (a unit inside a group that takes its fill from the
//   group), 'missing-rel' (a picture / link the file does not have), 'unsupported-rel' (a relationship that is not a picture, a hyperlink or a slide link: media, embedded objects, custom data), 'too-large', 'unsafe-structure'.
import { arrangeUnit } from './native-layers.js';
import { kid } from '../pptx/parser.js';

const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const CLONABLE = new Set(['shape', 'image', 'line', 'group']);
const REL_OK = new Set(['image', 'hyperlink', 'slide']);
const MAX_DEPTH = 200; const MAX_UNIT = 1000;
const KIND_WORD = { table: 'a table', chart: 'a chart', diagram: 'SmartArt', ole: 'an embedded object', frame: 'this content', content: 'this content', unknown: 'an unrecognised element' };

/** The reason words, as a sentence for the status line. `detail` = the kind / relationship type the reason names. */
export function dupReasonText(reason, detail) {
  const t = {
    'no-slide': 'there is no slide to copy on', 'wrong-slide': 'it is not on the slide that is shown', unknown: 'the element is not on this slide', 'not-slide': 'it belongs to the layout or master, which are not copied', deleted: 'it is deleted in the preview', hidden: 'it is hidden',
    'not-drawn': 'it is not drawn, so there is nothing to copy', unplaced: 'it has no position in the file', 'alternate-content': 'it is part of alternate content (two versions of one element), which is not copied',
    'unsupported-kind': `${KIND_WORD[detail] || 'this kind of element'} cannot be duplicated yet (tables, charts, SmartArt, embedded objects and unrecognised content are not copied)`,
    'no-transform': 'its group has no position of its own', sheared: 'it sits in a group that is scaled unevenly and rotated, so a copy outside the group could not look the same',
    'group-fill': 'it takes its fill from its group, which a copy outside the group would lose', 'missing-rel': 'a picture or link it uses is missing from the file',
    'unsupported-rel': `it uses ${detail || 'other'} content (media, embedded objects or custom data), which cannot be copied safely`, 'too-large': 'it holds too many elements to copy', 'unsafe-structure': 'the structure of the slide is not consistent', 'clone-failed': 'the copy could not be made',
  }[reason];
  return t || 'this element could not be duplicated';
}

/** Every relationship id (an attribute in the relationships namespace) in an element's own XML: a leaf's whole subtree, a group's own properties only (its children are elements of their own). */
function ownRids(e) {
  const out = new Set();
  const scan = (root) => { for (const n of [root, ...root.getElementsByTagName('*')]) for (const a of n.attributes) if (a.namespaceURI === NS_R && a.value) out.add(a.value); };
  if (!e.el) return out;
  if (e.kind === 'group') { for (const k of e.el.children) if (k.localName === 'nvGrpSpPr' || k.localName === 'grpSpPr') scan(k); } else scan(e.el);
  return out;
}

/**
 * What duplicating `id` would copy, without doing it. `ctx` = { gone: Set of the ids deleted in the preview }. Returns { ok: true, id, unit (the id of the element that is copied), viaGroup, members (the scene elements of the
 * copy, the unit first, in document order), pruned (deleted elements left out), nested (the unit is inside another group) } or { ok: false, reason, detail? } (see the header).
 */
export function planDuplicate(scene, id, ctx = {}) {
  const no = (reason, detail) => ({ ok: false, reason, ...(detail ? { detail } : {}) });
  if (!scene || !scene.byId || !scene.part || !Array.isArray(scene.elements) || !(scene.width > 0) || !(scene.height > 0)) return no('no-slide');
  const gone = ctx.gone || new Set();
  const e = scene.byId.get(id);
  if (!e) return no('unknown');
  if (e.origin !== 'slide') return no('not-slide');
  const u = scene.byId.get(arrangeUnit(scene, id)) || e;
  const up = new Set([u.id]);
  for (let pid = u.parentId; pid != null;) { // inside alternate content, at any depth: one of two versions of the same element
    const p = scene.byId.get(pid);
    if (!p || up.has(pid) || up.size > MAX_DEPTH) return no('unsafe-structure');
    up.add(pid);
    if (p.kind === 'alt') return no('alternate-content');
    pid = p.parentId;
  }
  const isGone = (x) => !!x.deleted || gone.has(x.id);
  if (isGone(e) || isGone(u)) return no('deleted');
  if (e.hidden || u.hidden) return no('hidden');
  const members = []; const pruned = []; const seen = new Set(); let bad = null;
  const walk = (x, depth) => {
    if (bad) return;
    if (depth > MAX_DEPTH || seen.has(x.id)) { bad = no('unsafe-structure'); return; }
    seen.add(x.id);
    if (isGone(x)) { pruned.push(x); return; } // (what is inside a deleted element is deleted with it)
    if (members.length >= MAX_UNIT) { bad = no('too-large'); return; }
    members.push(x);
    for (const k of x.childIds || []) { const c = scene.byId.get(k); if (!c || c.parentId !== x.id) { bad = no('unsafe-structure'); return; } walk(c, depth + 1); }
  };
  walk(u, 0);
  if (bad) return bad;
  for (const x of members) {
    if (x.kind === 'alt') return no('alternate-content');
    if (!CLONABLE.has(x.kind)) return no('unsupported-kind', x.kind);
    if (!x.rendered) return no('not-drawn');
    if (!x.el) return no('unsafe-structure');
    if (x.kind === 'group') { if (!x.xfrm) return no('no-transform'); } else if (!x.world) return no('unplaced');
    for (const rid of ownRids(x)) {
      const rel = scene.rels && scene.rels.get ? scene.rels.get(rid) : null;
      if (!rel) return no('missing-rel', rid);
      if (!REL_OK.has(rel.kind)) return no('unsupported-rel', rel.kind);
    }
  }
  const nested = u.parentId != null;
  if (nested) {
    if (!u.world || !Number.isFinite(u.world.cx) || !Number.isFinite(u.world.cy)) return no('unplaced');
    if (u.world.shear) return no('sheared');
    const props = kid(u.el, u.kind === 'group' ? 'grpSpPr' : 'spPr');
    if (props && kid(props, 'grpFill')) return no('group-fill');
  }
  return { ok: true, id, unit: u.id, viaGroup: u.id !== id, members, pruned, nested };
}

/** Every shape id the slide of `scene` uses: its elements' ids and every cNvPr id of its XML (also what the scene does not walk). A new shape gets an id above all of them. */
export function usedShapeIds(scene) {
  const used = new Set();
  for (const e of scene.all || []) if (e.origin === 'slide') { const n = Number(e.xmlId); if (Number.isFinite(n)) used.add(n); }
  if (scene.doc) for (const c of scene.doc.getElementsByTagNameNS('*', 'cNvPr')) { const n = Number(c.getAttribute('id')); if (Number.isFinite(n)) used.add(n); }
  return used;
}

/** Write the frame `f` ({ x, y, w, h } EMU; with `attrs`: rot (degrees), flipH, flipV too) into the <a:xfrm> of a copied element, making it when the element had none (a placeholder). chOff / chExt are never touched. */
function writeFrame(doc, node, f) {
  const holder = kid(node, node.localName === 'grpSp' ? 'grpSpPr' : 'spPr');
  if (!holder) throw new Error('the element has no shape properties');
  let xf = kid(holder, 'xfrm'); if (!xf) { xf = doc.createElementNS(NS_A, 'a:xfrm'); holder.insertBefore(xf, holder.firstChild); }
  let off = kid(xf, 'off'); if (!off) { off = doc.createElementNS(NS_A, 'a:off'); xf.insertBefore(off, xf.firstChild); }
  let ext = kid(xf, 'ext'); if (!ext) { ext = doc.createElementNS(NS_A, 'a:ext'); xf.insertBefore(ext, off.nextSibling); }
  off.setAttribute('x', String(Math.round(f.x))); off.setAttribute('y', String(Math.round(f.y)));
  ext.setAttribute('cx', String(Math.max(0, Math.round(f.w)))); ext.setAttribute('cy', String(Math.max(0, Math.round(f.h))));
  if (f.attrs) {
    for (const a of ['rot', 'flipH', 'flipV']) xf.removeAttribute(a);
    const rot = Math.round((((f.rot || 0) % 360) + 360) % 360 * 60000) % 21600000;
    if (rot) xf.setAttribute('rot', String(rot));
    if (f.flipH) xf.setAttribute('flipH', '1'); if (f.flipV) xf.setAttribute('flipV', '1');
  }
}

/**
 * The copy of the unit of `plan`. `o` = { firstId (the first free shape id: the copy's shapes get firstId, firstId + 1, ... in document order, the unit first), newRid() (the next free relationship id), frame (see writeFrame), name (the
 * unit's new name) }. Throws when the XML cannot be made safely (the caller refuses with 'clone-failed' and nothing has been changed: this reads the scene and works on a copy of its XML).
 * Returns { xml (serialised), ids (the new shape ids, the unit first), map (Map: old scene id -> new scene id, for every element of the copy), rels ([{ rid, from, kind, target, external }]), dropped: { connections } }.
 */
export function buildClone(scene, plan, o) {
  const u = scene.byId.get(plan.unit); const doc = u.el.ownerDocument;
  const copy = u.el.cloneNode(true);
  const mirror = new Map(); const link = (a, b) => { mirror.set(a, b); for (let i = 0; i < a.children.length; i++) link(a.children[i], b.children[i]); }; link(u.el, copy);
  for (const x of plan.pruned) { const n = mirror.get(x.el); if (n && n.parentNode) n.parentNode.removeChild(n); } // (elements deleted in the preview are not copied)
  // fresh shape ids
  const map = new Map(); const idMap = new Map(); const ids = []; let nid = o.firstId;
  for (const x of plan.members) {
    const n = mirror.get(x.el); const nv = [...n.children].find((c) => /^nv/.test(c.localName)); const c = nv && [...nv.children].find((k) => k.localName === 'cNvPr');
    if (!c) throw new Error('an element has no cNvPr');
    const old = c.getAttribute('id'); if (old != null && old !== '' && !idMap.has(old)) idMap.set(old, nid);
    c.setAttribute('id', String(nid)); ids.push(nid); map.set(x.id, `${scene.part}#${nid}`); nid++;
  }
  const rootNv = [...copy.children].find((c) => /^nv/.test(c.localName)); const rootC = [...rootNv.children].find((k) => k.localName === 'cNvPr');
  if (o.name != null) rootC.setAttribute('name', o.name);
  // connectors: an end that names a shape of the copy follows it, any other end is dropped
  let connections = 0;
  for (const tag of ['stCxn', 'endCxn']) for (const c of [...copy.getElementsByTagNameNS('*', tag)]) { const k = idMap.get(c.getAttribute('id')); if (k != null) c.setAttribute('id', String(k)); else { c.parentNode.removeChild(c); connections++; } }
  // a16:creationId identifies one shape: a copy gets none
  for (const n of [...copy.getElementsByTagNameNS('*', 'creationId')]) {
    let p = n.parentNode; p.removeChild(n);
    while (p && p !== copy.parentNode && p.children.length === 0 && (p.localName === 'ext' || p.localName === 'extLst')) { const q = p.parentNode; if (!q) break; q.removeChild(p); p = q; }
  }
  // fresh relationship ids, one per relationship the copy uses
  const ridMap = new Map(); const rels = [];
  const remap = (root) => {
    for (const n of [root, ...root.getElementsByTagName('*')]) for (const a of [...n.attributes]) {
      if (a.namespaceURI !== NS_R || !a.value) continue;
      let nr = ridMap.get(a.value);
      if (!nr) { const rel = scene.rels.get(a.value); if (!rel) throw new Error(`no relationship ${a.value}`); nr = o.newRid(); ridMap.set(a.value, nr); rels.push({ rid: nr, from: a.value, kind: rel.kind, target: rel.target, external: !!rel.external }); }
      a.value = nr;
    }
  };
  for (const x of plan.members) { const n = mirror.get(x.el); if (x.kind === 'group') { for (const k of [...n.children]) if (k.localName === 'nvGrpSpPr' || k.localName === 'grpSpPr') remap(k); } else remap(n); }
  writeFrame(doc, copy, o.frame);
  const xml = new XMLSerializer().serializeToString(copy);
  const back = new DOMParser().parseFromString(xml, 'application/xml'); // the record must be readable again (it is parsed every time the slide is built)
  if (back.getElementsByTagName('parsererror').length || back.documentElement.localName !== copy.localName || back.getElementsByTagNameNS('*', 'cNvPr').length < ids.length) throw new Error('the copy is not valid XML');
  return { xml, ids, map, rels, dropped: { connections } };
}
