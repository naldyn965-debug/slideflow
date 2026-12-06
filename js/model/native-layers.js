// Native N3: layers & ordering of ORIGINAL PPTX elements (read-only structure logic). Pure functions, no state, nothing is written anywhere:
//   siblingsOf(scene, parentId)           the elements that share one level of the slide's tree, in the order the file (and the preview) has them
//   resolveOrder(saved, base)             a saved order applied to the elements that exist now
//   participates(scene, id, gone)         whether a unit (an element, or a group / wrapper with what is inside it) is drawn and visible
//   planMove(scene, id, to, ctx)          what Bring to Front / Send to Back / Bring Forward / Send Backward would do to one element, without doing it
//   arrangeInfo(scene, id, ctx)           which of the four a button may offer for an element (the page switches its buttons with it)
//   stackZ(scene, savedOf)                the stacking order of the whole slide as a z value per element (what the renderer draws and the hit test compares)
//   layerTree(scene, ctx)                 the rows of the Layers panel: every element of the slide that is still there, topmost first, groups with what is inside them (Manual Layers)
//   planDrop(scene, id, target, side, ctx) what dropping one element above / below one of its SIBLINGS would do, without doing it (Manual Layers)
//   arrangeUnit(scene, id)                the element the four arrange buttons really move for a selected element: its wrapper group when it is the ONLY child of that group (wrapped pictures)
//   moveReport(scene, id, to, ctx)        diagnostics: why a button move is refused, or why it changes nothing, as a reason word and a sentence (the unit that would move included)
// The PPTX XML, the parsed documents and the Scene Model are only READ. The edit-state (js/model/edit-state.js) keeps the result as its `stacks` records; the XML is never changed and the scene keeps the
// z it was built with, so a change of order is temporary (it lives and dies with the open preview), a scene built again from the file gives the same ids and the same z, and a later export decides what to write
// from the records.
//
// WHAT "ORDER" MEANS HERE
//   - The slide is a tree: the slide's own level (the <p:spTree>), and inside it groups (<p:grpSp>, to any depth) and mc:AlternateContent wrappers. Z order is the order of the CHILDREN of a node: the first child is the
//     lowest. A group is ONE unit in its parent's list (its children travel with it and keep their own order); an element can only change places with its SIBLINGS, never leave its group and never cross into another one.
//     That is exactly what PowerPoint does, and it is why a level is the unit of every record: one record per level that was reordered.
//   - The elements made in the preview are children of the slide's own level (they are never in a group). They share that level with the elements of the file, so an element made in the preview can be put behind
//     an element of the file and the other way round. (Before N3 they were always above every element of the file.)
//   - Master and layout shapes are template parts, not slide content: they stay behind the slide, and are never reordered.
//
// WHAT A STEP DOES
//   - 'forward' / 'backward' = one step: the element changes places with the nearest sibling UNIT above / below it that takes part (see below), and lands right next to it. 'front' / 'back' = the very top / bottom of the
//     level. A step that has nothing to pass (the element already is the top / bottom unit that takes part) changes nothing and says so (`changed: false`).
//   - A unit TAKES PART when something of it is drawn and visible: a leaf that is drawn (not the other branch of alternate content), placed (has a position), not hidden and not deleted in the preview; a group or
//     wrapper when any leaf below it takes part. Deleted, hidden, undrawn and unplaced siblings are never passed as a step (they cannot be seen, so a step "over" them would change nothing the person can see); they
//     keep their place in the list (the list is complete, nothing is dropped), so the order a later export reads is still the full one. 'front' / 'back' go past them too.
//
// REFUSED (a reason, and NOTHING changes): 'no-slide', 'unknown' (not in the scene), 'not-slide' (a master / layout shape), 'deleted', 'hidden', 'not-drawn' (the undrawn branch of alternate content, a group that has
//   nothing drawn in it), 'unplaced' (no position), 'unsupported' (inside mc:AlternateContent: the wrapper itself can be moved, what is inside it cannot be reordered), 'bad-position' (not one of the four words),
//   'unsafe-structure' (the scene's tree is not consistent: a child list that does not match the elements' parents, a cycle), 'stale-scene' (the scene was built before the elements made in the preview, or their order, changed).
// A DROP (Manual Layers) is refused with the reasons above for the element itself, and with 'bad-side' (not 'above' / 'below'), 'self' (dropped on itself), 'unknown-target' (not in the scene), 'other-level' (the target is not
//   a sibling: a drop never leaves a group and never enters another one), 'target-deleted' (deleted in the preview since the panel was drawn).
// (imports nothing: it only reads the scene it is given)

export const MOVES = ['front', 'back', 'forward', 'backward'];
/** A group or an alternate-content wrapper: an element that only holds others (the same rule as js/model/native-delete.js). */
const isContainer = (e) => !!e && (e.kind === 'group' || e.kind === 'alt');
const MAX_DEPTH = 200; // a tree deeper than this is not a slide this module trusts

/**
 * The ids of the elements that share one level of the slide, from the lowest, as the file has them (the elements made in the preview after them, as the scene has them), or null when the scene's tree is not
 * consistent there. `parentId` null = the slide's own level; otherwise a group or an alternate-content wrapper of the slide.
 */
export function siblingsOf(scene, parentId = null) {
  if (!scene || !scene.byId || !Array.isArray(scene.elements)) return null;
  const pid = parentId == null ? null : parentId;
  const mine = scene.elements.filter((e) => e.origin === 'slide' && (e.parentId == null ? null : e.parentId) === pid);
  const ids = mine.map((e) => e.id);
  if (new Set(ids).size !== ids.length) return null;
  if (pid == null) return ids;
  const p = scene.byId.get(pid);
  if (!p || p.origin !== 'slide' || !isContainer(p) || !Array.isArray(p.childIds)) return null;
  const list = p.childIds;
  if (new Set(list).size !== list.length || list.length !== ids.length) return null;
  const have = new Set(ids);
  for (const k of list) { const c = scene.byId.get(k); if (!c || c.parentId !== pid || !have.has(k)) return null; }
  return list.slice();
}

/** `saved` (the ids a record holds, lowest first, or null) applied to `base` (the ids that exist): what is not in `base` any more is dropped, what is new goes on top in `base` order, nothing is repeated. */
export function resolveOrder(saved, base) {
  const have = new Set(base); const seen = new Set(); const out = [];
  for (const id of Array.isArray(saved) ? saved : []) if (have.has(id) && !seen.has(id)) { seen.add(id); out.push(id); }
  for (const id of base) if (!seen.has(id)) out.push(id);
  return out;
}

const visibleLeaf = (e, gone) => !isContainer(e) && e.origin === 'slide' && !!e.rendered && !!e.world && !e.hidden && !e.deleted && !gone.has(e.id);

/** True when something of the unit `id` (the element, or a group / wrapper and everything below it) is drawn and visible. */
export function participates(scene, id, gone = new Set()) {
  const first = scene && scene.byId ? scene.byId.get(id) : null; if (!first) return false;
  const todo = [first]; const seen = new Set();
  while (todo.length) {
    const e = todo.pop(); if (seen.has(e.id)) continue; seen.add(e.id);
    if (isContainer(e)) { for (const k of e.childIds || []) { const c = scene.byId.get(k); if (c) todo.push(c); } } else if (visibleLeaf(e, gone)) return true;
  }
  return false;
}

/**
 * What `to` ('front' | 'back' | 'forward' | 'backward') would do to element `id`, without doing it. `ctx` = { gone: Set of the ids deleted in the preview, addedIds: the ids of the elements made on this slide in the order the edit-state has them (an array or a Set), in the
 * preview, saved(parentId): the order a record holds for that level, or null }. Returns { ok: true, id, parentId, from, to (indexes in the level's complete list), count, current (that list now), next (that list after the move),
 * changed, passed (the units it goes past that take part, nearest first), base } or { ok: false, reason } (see the header).
 */
export function planMove(scene, id, to, ctx = {}) {
  if (!scene || !scene.byId || !scene.part || !Array.isArray(scene.elements)) return { ok: false, reason: 'no-slide' };
  const gone = ctx.gone || new Set();
  const e = scene.byId.get(id);
  if (!e) return { ok: false, reason: 'unknown' };
  if (e.origin !== 'slide') return { ok: false, reason: 'not-slide' };
  if (e.deleted || gone.has(id)) return { ok: false, reason: 'deleted' };
  const seenUp = new Set([id]);
  for (let pid = e.parentId; pid != null;) { // inside alternate content, at any depth: the other branch is a twin of this one in the file, so the order inside it is not changed here
    const p = scene.byId.get(pid);
    if (!p || seenUp.has(pid) || seenUp.size > MAX_DEPTH) return { ok: false, reason: 'unsafe-structure' };
    seenUp.add(pid);
    if (p.kind === 'alt') return { ok: false, reason: 'unsupported' };
    pid = p.parentId;
  }
  if (!isContainer(e)) {
    if (!e.rendered) return { ok: false, reason: 'not-drawn' };
    if (!e.world) return { ok: false, reason: 'unplaced' };
    if (e.hidden) return { ok: false, reason: 'hidden' };
  } else if (!participates(scene, id, gone)) return { ok: false, reason: 'not-drawn' };
  if (!MOVES.includes(to)) return { ok: false, reason: 'bad-position' };
  const parentId = e.parentId == null ? null : e.parentId;
  const base = siblingsOf(scene, parentId);
  if (!base || !base.includes(id)) return { ok: false, reason: 'unsafe-structure' };
  if (parentId == null) { // the scene must know exactly the elements the edit-state says were made on this slide
    const inScene = scene.elements.filter((x) => x.added).map((x) => x.id); const inState = [...(ctx.addedIds || [])]; // the same elements in the same order (the scene lists them in the order the edit-state had when it was built)
    if (inScene.length !== inState.length || !inScene.every((k, i) => k === inState[i])) return { ok: false, reason: 'stale-scene' };
  }
  const current = resolveOrder(typeof ctx.saved === 'function' ? ctx.saved(parentId) : null, base);
  const from = current.indexOf(id); const n = current.length;
  const takes = current.map((k) => participates(scene, k, gone));
  let at = from; const passed = [];
  if (to === 'forward') { for (let j = from + 1; j < n; j++) if (takes[j]) { at = j; passed.push(current[j]); break; } }
  else if (to === 'backward') { for (let j = from - 1; j >= 0; j--) if (takes[j]) { at = j; passed.push(current[j]); break; } }
  else if (to === 'front') { for (let j = from + 1; j < n; j++) if (takes[j]) passed.push(current[j]); if (passed.length) at = n - 1; }
  else { for (let j = from - 1; j >= 0; j--) if (takes[j]) passed.push(current[j]); if (passed.length) at = 0; }
  const next = current.slice();
  if (at !== from) { next.splice(from, 1); next.splice(at, 0, id); }
  return { ok: true, id, parentId, from, to: at, count: n, current, next, changed: at !== from, passed, base };
}

/** What the arrange buttons may offer for element `id`: { ok: true, canForward, canBackward, index, count, parentId } (index = its place among the units of its level that take part, 0 = lowest; count = how many) or { ok: false, reason }. */
export function arrangeInfo(scene, id, ctx = {}) {
  const f = planMove(scene, id, 'forward', ctx); if (!f.ok) return f;
  const b = planMove(scene, id, 'backward', ctx);
  const gone = ctx.gone || new Set(); const live = f.current.filter((k) => participates(scene, k, gone));
  return { ok: true, canForward: f.changed, canBackward: b.changed, index: live.indexOf(id), count: live.length, parentId: f.parentId };
}

/**
 * Wrapped pictures: the element the four arrange buttons really move when `id` is selected. A group cannot be selected on the slide, and a group that holds ONLY this element leaves the element no sibling to
 * pass, so the buttons on the element itself could never change anything. Design-tool exports wrap every picture (a <p:sp> with a picture fill, or a <p:pic>) in a group of its own, so for those pictures the group is the unit
 * that stands for them. The element does not leave its group (that rule is untouched): the group moves with it. Climbs while the parent is a slide group whose only child is the unit (a wrapper in a wrapper) and stops
 * at the first level that has other children, at the slide's own level, or at alternate content (nothing inside it is reordered). Returns `id` itself when no group stands for the element (or it is not in the scene).
 */
export function arrangeUnit(scene, id) {
  const first = scene && scene.byId ? scene.byId.get(id) : null; if (!first || first.origin !== 'slide') return id;
  let cur = first;
  for (let n = 0; n < MAX_DEPTH && cur.parentId != null; n++) {
    const p = scene.byId.get(cur.parentId);
    if (!p || p.origin !== 'slide' || p.kind !== 'group' || !Array.isArray(p.childIds) || p.childIds.length !== 1 || p.childIds[0] !== cur.id) break;
    cur = p;
  }
  return cur.id;
}

const REASON_TEXT = {
  'no-slide': 'there is no slide to arrange', unknown: 'the element is not in the scene', 'not-slide': 'it belongs to the layout or master, which always stay behind the slide', deleted: 'it is deleted in the preview',
  hidden: 'it is hidden', 'not-drawn': 'it is not drawn (the other branch of alternate content, or a group with nothing drawn in it)', unplaced: 'it has no position in the file', unsupported: 'it is inside alternate content, so its order cannot be changed here',
  'bad-position': 'the move is not one of front, back, forward, backward', 'unsafe-structure': 'the slide\'s tree is not consistent', 'stale-scene': 'the scene is older than the elements made in the preview',
};
const NOOP_TEXT = { top: 'it is already the top unit that takes part on its level', bottom: 'it is already the lowest unit that takes part on its level', 'no-peer': 'no other unit on its level takes part, so there is nothing to pass' };

/**
 * Diagnostics (wrapped pictures): what a button move of element `id` does and, when it does not move anything, the exact reason. `ctx` is what planMove takes. Returns
 *   { ok: false, id, unit, reason, text }   the move is refused (`reason` = planMove's word, for the element itself first, then for the unit that stands for it; `text` says it in a sentence), or
 *   { ok: true, id, unit, viaGroup, changed, noop, text, parentId }   `unit` = the element that moves (its wrapper group when `viaGroup`); `noop` is null when `changed`, else 'top' | 'bottom' | 'no-peer'.
 * Reads the scene only; it is what the audit of a deck (tests/audit-pictures.mjs) prints for every picture.
 */
export function moveReport(scene, id, to, ctx = {}) {
  const unit = arrangeUnit(scene, id);
  const refuse = (reason) => ({ ok: false, id, unit, reason, text: REASON_TEXT[reason] || reason });
  const own = planMove(scene, id, to, ctx); if (!own.ok) return refuse(own.reason);
  const plan = unit === id ? own : planMove(scene, unit, to, ctx); if (!plan.ok) return refuse(plan.reason);
  const rep = { ok: true, id, unit, viaGroup: unit !== id, changed: plan.changed, noop: null, text: '', parentId: plan.parentId };
  if (plan.changed) return rep;
  const gone = ctx.gone || new Set();
  const peers = plan.current.filter((k) => k !== unit && participates(scene, k, gone));
  rep.noop = !peers.length ? 'no-peer' : (to === 'front' || to === 'forward') ? 'top' : 'bottom'; rep.text = NOOP_TEXT[rep.noop];
  return rep;
}

/**
 * The stacking order of the whole slide as a z value for every element of the SLIDE (master and layout shapes are not in it): walks the tree level by level, applies `savedOf(parentId)` (the order a record holds for
 * that level, or null) and gives the elements, in that depth-first order, the z values the scene gave the slide's elements, lowest first. So the SET of z values is the scene's own and an unchanged order gives back each
 * element's own z. Returns an empty Map when the tree is not consistent (the slide is then drawn as the scene has it).
 */
export function stackZ(scene, savedOf = () => null) {
  const out = new Map();
  if (!scene || !scene.byId || !Array.isArray(scene.all)) return out;
  const slide = scene.all.filter((e) => e.origin === 'slide');
  const flat = []; const seen = new Set();
  const walk = (parentId, depth) => {
    if (depth > MAX_DEPTH) return false;
    const base = siblingsOf(scene, parentId); if (!base) return false;
    for (const id of resolveOrder(savedOf(parentId), base)) {
      if (seen.has(id)) return false;
      seen.add(id); flat.push(id);
      const e = scene.byId.get(id);
      if (e && e.childIds && e.childIds.length && !walk(id, depth + 1)) return false;
    }
    return true;
  };
  if (!walk(null, 0) || flat.length !== slide.length) return out;
  const ids = new Set(slide.map((e) => e.id));
  if (!flat.every((k) => ids.has(k))) return out;
  const slots = slide.map((e) => e.z); if (!slots.every((z) => Number.isFinite(z))) return out;
  slots.sort((a, b) => a - b);
  flat.forEach((id, k) => out.set(id, slots[k]));
  return out;
}

/**
 * Manual Layers: the rows of the Layers panel for the slide of `scene`, TOPMOST first, depth first: every element of the slide that is still there (deleted ones are not listed; master / layout shapes are not slide content), a group
 * followed by what is inside it, level by level in the order the saved records say (`ctx` = what planMove takes). An alternate-content wrapper is ONE row (what is inside it is not listed: it cannot be reordered, and its two branches
 * are twins of each other). Returns { ok: true, rows: [{ id, parentId (null = the slide's own level), depth, kind, name, container (a group or a wrapper), added, hidden, movable (a drag may start on it), why (the reason it may not,
 * the word planMove refuses with, or '') }] } or { ok: false, reason: 'no-slide' | 'unsafe-structure' } when the scene's tree is not consistent (nothing is listed then).
 */
export function layerTree(scene, ctx = {}) {
  if (!scene || !scene.byId || !scene.part || !Array.isArray(scene.elements)) return { ok: false, reason: 'no-slide' };
  const gone = ctx.gone || new Set(); const rows = []; const seen = new Set();
  const walk = (parentId, depth) => {
    if (depth > MAX_DEPTH) return false;
    const base = siblingsOf(scene, parentId); if (!base) return false;
    const level = resolveOrder(typeof ctx.saved === 'function' ? ctx.saved(parentId) : null, base);
    for (let k = level.length - 1; k >= 0; k--) { // (the list holds the lowest first; the panel shows the topmost first)
      const id = level[k]; const e = scene.byId.get(id);
      if (!e || seen.has(id)) return false;
      seen.add(id);
      if (e.deleted || gone.has(id)) continue; // gone from the preview: it keeps its place in the record, not a row
      const plan = planMove(scene, id, 'front', ctx);
      rows.push({ id, parentId: parentId == null ? null : parentId, depth, kind: e.kind, name: e.name || '', container: isContainer(e), added: !!e.added, hidden: !!e.hidden, movable: plan.ok, why: plan.ok ? '' : plan.reason });
      if (e.kind === 'group' && e.childIds && e.childIds.length && !walk(id, depth + 1)) return false;
    }
    return true;
  };
  if (!walk(null, 0)) return { ok: false, reason: 'unsafe-structure' };
  return { ok: true, rows };
}

/**
 * Manual Layers: what dropping element `id` right ABOVE (`side` 'above' = in front of, one step higher in the list) or right BELOW (`side` 'below') its sibling `target` would do, without doing it. The target must share the element's
 * level (a drop never leaves a group, never enters another one, and a group is one unit). Everything planMove refuses for the element is refused here too (the drop is a move of that element), and a stale target is refused
 * ('unknown-target', 'other-level', 'target-deleted'). Returns what planMove returns ({ ok: true, id, parentId, from, to, count, current, next, changed, passed, base }, plus `target` and `side`) or { ok: false, reason }.
 */
export function planDrop(scene, id, target, side, ctx = {}) {
  const plan = planMove(scene, id, 'front', ctx); // (the element's own checks, the level's list and its order now)
  if (!plan.ok) return plan;
  if (side !== 'above' && side !== 'below') return { ok: false, reason: 'bad-side' };
  if (target === id) return { ok: false, reason: 'self' };
  const t = scene.byId.get(target);
  if (!t) return { ok: false, reason: 'unknown-target' };
  if (!plan.current.includes(target)) return { ok: false, reason: 'other-level' };
  if (t.deleted || (ctx.gone && ctx.gone.has(target))) return { ok: false, reason: 'target-deleted' };
  const next = plan.current.filter((k) => k !== id); const at = next.indexOf(target);
  next.splice(side === 'above' ? at + 1 : at, 0, id); // (the list holds the lowest first: right above the target = right after it)
  const from = plan.current.indexOf(id); const to = next.indexOf(id);
  const passed = plan.current.filter((k) => k !== id && (from < to ? plan.current.indexOf(k) > from && next.indexOf(k) < to : plan.current.indexOf(k) < from && next.indexOf(k) > to) && participates(scene, k, ctx.gone || new Set()));
  return { ok: true, id, parentId: plan.parentId, from, to, count: plan.count, current: plan.current, next, changed: !next.every((k, i) => k === plan.current[i]), passed, base: plan.base, target, side };
}
