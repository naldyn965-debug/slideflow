// Temporary edit-state (Phase 3.2.3-B moves, Phase 3.2.4-B resizes, Phase 3.2.5-B text, Phase 3.2.6-A styles): the place where COMPLETED drag movements, COMPLETED resizes, COMPLETED text edits and COMPLETED style edits are kept. It is a small in-memory model that sits NEXT TO the Scene Model and never inside it:
//   - the PPTX XML stays the single source of truth and is never touched (no xfrm is written, nothing is exported, nothing is saved: this model lives and dies with the open preview);
//   - the Scene Model (scene.byId, e.world, e.xfrm, the DOM of the slide parts) is only READ here; a scene is always built from the untouched file, so a scene rebuilt later gives the same
//     ids and the same file positions, and the edit-state is simply applied on top of it again (that is how a move survives a redraw, another slide, or another tab);
//   - only a COMPLETED move is committed (a pointerup of the dragging pointer). A cancelled drag never reaches this module, so an earlier committed move is exactly what it was.
//
// What is stored per moved element (one record per element id, the TOTAL move since the file, not a list of steps):
//   slideDelta   { dx, dy }  the move in SLIDE space, in points (what the preview draws; exact at every zoom because it is scaled by --u, never stored in pixels)
//   localDelta   { dx, dy }  the same move in the element's PARENT coordinate space, in EMU: the slide itself for a top-level element, the child space (chOff / chExt) of the
//                            parent group for a group child, through any number of nested groups. This is the change an element's own <a:off> would need in the file.
//   origin       { x, y }    the element's own <a:off> in the file (EMU, same space as localDelta)
//   position     { x, y }    origin + localDelta
//
// RESIZES (Phase 3.2.4-B) are kept next to the moves, in their own records (one per element id, the TOTAL resize since the file), so a move record is exactly what it was in 3.2.3-B:
//   slideFrame   { w, h, tx, ty }   what the drag preview draws, in slide POINTS: the frame's size in its own (rotated) axes, and the shift of its centre from the file frame's centre (the resize alone: a move is separate)
//   scale        { sx, sy }         slideFrame size / the file frame's world size, per axis (an axis the file gives under FLAT_PT is not scaled: 1)
//   origin       { x, y, w, h }     the element's own <a:off> and <a:ext> in the file (EMU, parent coordinate space)
//   extent       { w, h }           the resized <a:ext> in the same space: origin.w * sx, origin.h * sy
//   localShift   { dx, dy }         the shift of the frame's centre in the PARENT space (EMU): the same inverse of the parent's linear part as for a move (a group's rotation, flips and non-uniform scale are undone)
//   position     { x, y }           the resized <a:off> when the element is not moved: origin.x + localShift.dx - (extent.w - origin.w) / 2 (the centre moves by localShift, the size changes about the centre)
// Why this is exact: the preview stretches the frame about its centre in its own axes. The element's own rotation and flips act about its centre, so they leave centre and axes alone; the parent's
// child space only scales the box: world size = own extent * |column of the world matrix|, which does not depend on the extent. So scaling the own extent by (sx, sy) scales the drawn frame by the
// same factors, and the centre goes where the slide shift says through the same L^-1 as a move. Rotation and flips stay in the file as they are, nothing about the group is touched.
// TEXT edits (Phase 3.2.5-B) are kept in a third map, one record per element id, the TOTAL text change since the file, only the runs that changed:
//   paras   [ { p, runs: [ { r, text, was } ], fill?: { text } } ]
//           p = index into the resolved paragraphs (e.text.paras[p], the same order as the <a:p> of the shape), r = index into e.text.paras[p].runs (br entries count), text = the run's new text,
//           was = its text in the file (a record is only applied where the file text is still `was`), fill = text typed into an EMPTY paragraph (no run to hold it): it becomes one run with the
//           paragraph's default run (para.defRun: its <a:endParaRPr> + the inheritance chain) as its formatting.
// Only text strings are stored. Every run keeps the formatting it resolved to (size, font, colour, link, rtl flag, ...), paragraphs keep their direction, alignment, bullet and level, line breaks stay
// where they are. effectiveText(e) returns the resolved text with the record applied as NEW objects (the Scene Model is never written); a run's `src` ({ ci, s }: the child index of its <a:r> in the <a:p>
// and the script segment of its text; a fill run has src.def) says where a later export would write the text. Nothing here writes XML.
//
// STYLE edits (Phase 3.2.6-A) are kept in a fourth map, one record per element id, the TOTAL style change since the file, only what differs from the file's resolved value. Nothing here draws
// or writes anything: the Scene Model, the renderer, the controller, the UI and the XML are not touched by this module; a later phase reads these records.
//   text   { color?, size?, font?, b?, i? }   applied to EVERY run of the shape (and to the default run of an empty paragraph, so text typed there has it): color = 'RRGGBB' (upper case, alpha 1 as
//                                             PowerPoint writes it; hyperlink runs keep the theme's hyperlink colour), size = NOMINAL points (what <a:rPr sz> would hold, 1..4000, two decimals:
//                                             the resolved run.sz of a shape with a stored normAutofit fontScale is already multiplied by it), font = a typeface name, b / i = booleans
//   fill   { hex }                            a SOLID fill, 'RRGGBB' (replaces any fill the file has: solid, gradient, pattern, none; a picture fill is refused)
//   line   { hex }                            the colour of an outline that exists and is solid (width, dash, caps and joins stay as the file has them)
//   was    what the file has, for what the record holds: text.{color,size,font,b,i} (the value every affected run has in the file, null when the runs differ or the face is the theme's),
//          fill { type, hex, alpha }, line { hex, alpha } - so a later reader can tell a stale record from a current one.
// commitStyle(scene, id, patch) takes { text?, fill?, line? }; inside text: color / size / font / b / i. A value sets, `null` reverts that property (or, as text / fill / line themselves, the whole
// group), an absent key leaves it. A value equal to what the file has (for text properties: what EVERY affected run has) is not stored. No record is left when nothing differs. Everything is checked
// before anything is changed: a refused patch changes nothing. effectiveStyle(e, rec) and effectiveText(e, rec, styleRec) give the element as it looks with the records applied (new objects).
//
// frame(id) puts a move and a resize of one element together: the <a:off> / <a:ext> its own xfrm would hold in the file (the move and the resize are both centre shifts and add up).
//
// LAYERS (Phase 3.2.7-E). The elements made in the preview are drawn above every element of the file, in the order of their records: the scene walks addedFor(part) first to last and gives each a higher z, so the
// ORDER OF THE RECORDS IS THE STACKING ORDER (index 0 = the lowest of the elements made on that slide, the last = the topmost). layerOrder(part) reads it and reorderAdded(id, to) changes it ('front' | 'back' |
// 'forward' | 'backward' | an index): it only moves the record inside the list of its own slide, nothing else (no id, frame, text, style, move or resize changes; the elements of the file are not in the list and are never
// reordered, so they stay below). A change counts as a change of the content (version) and of the slide's added elements, so a scene built before it is built again.
//
// DELETIONS OF ORIGINAL ELEMENTS (Native N2). The elements of the file can be deleted in the preview. A deletion is a record in a fifth map (one per deleted element id), and NOTHING else changes: the PPTX XML, the parsed
// documents and the Scene Model keep the element (a scene built again from the file has it, flagged `deleted` by buildScene when it is given these records), so the deletion is temporary, lives and dies with the open preview, and
// is what a later export reads. A record is { id, part, slideIndex, xmlId, tag, kind, name, parentId, role, cause }: role = 'target' (the element the person deleted), 'descendant' (inside a deleted group / alternate-content wrapper)
// or 'emptied' (a group or wrapper whose last drawn child was deleted: it goes too, as in PowerPoint); cause = the id the person deleted. js/model/native-delete.js decides what one deletion covers and reports what the file still says
// about the deleted elements (connector ends, animation targets, relationship ids): deletionReport(scene). Everything kept for a deleted element (move, resize, text edit, style edit) is dropped with it, exactly as removeAdded does for an
// element made in the preview, and no later move / resize / text / style commit is accepted for it (reason 'deleted'), so no record can point at a deleted element. Elements made in the preview are not deleted here (removeAdded); an element
// of the file that is deleted keeps its xml id taken (the scene still has it), so a new element never reuses the id a connector or an animation of the file may still name. (Undo / Redo of a deletion: see the next paragraphs.)
//
// LAYERS & ORDERING OF ORIGINAL ELEMENTS (Native N3). The stacking order of the slide is the order of the CHILDREN of each level of its tree (the slide's own level, and every group): the elements of the file and the elements
// made in the preview share the slide's own level, so one can be put in front of or behind the other. A level that was reordered has ONE record in a sixth map, `stacks` (one per level, key = part + parent id):
//   { key, part, slideIndex, parentId (null = the slide's own level), orig (the ids of the file's elements of that level, in the file's order), order (the COMPLETE list of that level's ids, lowest first) }
// and nothing else changes: the PPTX XML, the parsed documents and the Scene Model keep the file's order (a scene built again has the same ids and the same z; layerZ(scene) says what the DRAWING does with the records), so an order
// is temporary, lives and dies with the open preview, and is what a later export reads. A level with no record is in the file's order (the elements made in the preview above it, oldest first, as before N3); a record that
// would equal that order is not kept. An id a record does not know (an element made later) goes on top, an id that is gone (removed) is ignored, and removeAdded() takes an element out of its record, so no record can put a
// new element anywhere but on top. js/model/native-layers.js decides what a step covers (siblings only, a group is one unit, deleted / hidden / undrawn siblings are not passed, nothing inside alternate content): reorderElement().
// The elements made in the preview keep their own list too (addedFor / layerOrder = their order relative to each other, which every operation keeps equal to what the stack says), so the Layers panel and the scene need nothing new.
// Nothing here writes XML, and nothing outside this module writes a record.
//
// MANUAL LAYERS (after N3). placeElement(scene, id, target, side) puts an element right above / below one of its SIBLINGS (a drop on the Layers panel): the same ONE record per level as reorderElement, nothing else changes,
// and the refusals are planMove's plus the drop's own (js/model/native-layers.js: planDrop). layerTree(scene) is what the panel lists (every element still there, topmost first, groups with their children). Both only read the scene.
//
// NATIVE DUPLICATION (Native N4). duplicateNative(scene, id) copies an ORIGINAL element (a shape, text box, picture, picture-filled freeform, connector, or a whole group; the wrapper group when the element is the only child of one) as ONE record of the
// elements made in the preview, `added`, of kind 'clone': { id, part, xmlId, kind, name, xml (the copied subtree, serialised), ids (every new shape id, the unit first), rels ([{ rid, from, kind, target, external }]: a fresh relationship id for every relationship
// the copy uses, the same part behind it), from }. js/model/native-duplicate.js decides what is copied and what is refused and makes the copy; js/model/textbox.js turns the record into a detached element every time the scene is built
// (buildScene adds the record's relationships to a COPY of the slide's relationships), so the copy is an ordinary element that is selected, moved, resized, styled, edited, ordered, aligned and deleted like the original. The copy lands on top, offset by 4% of
// the slide's shorter side (the other way when that would leave the slide), at the frame the original has NOW (its committed move and resize applied); the committed text and style edits of every copied element, the order of the children inside a copied group and the
// moves / resizes of the children of a copied group are copied with new ids; deleted elements are left out. The original, the file, the parsed documents and the scene are not touched. Removing a copy (removeAdded) removes everything kept for the shapes inside it.
//
// UNDO / REDO (Native N5). EVERY operation above (move, resize, text edit, style edit, add, duplicate, remove / delete, arrange, Layers drop, align) is undoable, for the elements of the file and the elements made in the preview alike, through
// ONE mechanism and not one inverse per operation: `history` (js/model/history.js) keeps, per logical action, a snapshot of the WHOLE content of the seven maps above from before and from after it, and undo / redo put the one or the
// other back (restore). So the elements keep their ids, a duplicated group comes back with its children, its copied relationships and its inner order, a deleted element comes back with its move / resize / text / style records, and the
// order of every list (the stacking order of the elements made in the preview, of the levels, of the deletions) is exactly what it was. The records are IMMUTABLE for this to be safe: every record is frozen when a snapshot first holds it (a
// write to one throws instead of silently changing an old step) and a record is only ever replaced (setAddedText replaces the record of a text box instead of changing it). Snapshots share records, so an entry costs a few pointers.
// Every method that changes the content (commit, commitResize, commitText, commitStyle, discard*, addElement / addTextBox / addIcon, duplicate*, reorder*, placeElement, setAddedText, removeAdded, deleteNative) is wrapped when the edit-state
// is made: a call is ONE history entry unless it runs inside another run, and the page / the controller open a run of their own (`history.run(label, fn, { meta })`) around gestures that make several calls (align, distribute, reset) or
// need a label and a selection of their own. A call that changes nothing (a refusal, a no-op) leaves no entry. history.undo() / redo() restore a snapshot and bump `version`, so a scene built before is built again (the page's signature
// check does that) and the controller is attached again from the records. Nothing here, and nothing in the history, writes the PPTX XML, the parsed documents or the scene: restore only fills the seven maps. clear() (the deck is closing)
// empties the history too: it is the one change that is not a step.
//
// Why the local move is exact: an element's world matrix is W = M * Lm, with M = parent child space -> slide and Lm = the element's own box transform (translate to its centre, rotate,
// flip). Moving the box by l in the parent space gives W' = T(L * l) * W where L is the linear part of M (M's translation drops out). So the slide move d is reached by l = L^-1 * d: the
// group's rotation, flips and (non-uniform) scale are undone exactly, and the element's OWN rotation and flips never enter (they act about its centre, which only translates).
// M is taken from the scene as W * Lm^-1, so it holds for every element the scene placed, whatever put it there (own xfrm, inherited placeholder, nested groups, alternate content).
// A parent whose scale is zero (a collapsed group) has no inverse: such a move is refused ('singular') and the element stays where the file has it.
import { localMatrix, mul } from './scene.js';
import { MIN_PT, FLAT_PT, MAX_TIMES, SAME_PT } from './resize-limits.js';
import { paraRtl, isBlankText, defaultFrame, shapeFrame, ADDED_KINDS, ICON_KIND, CLONE_KIND, KIND_LABEL } from './textbox.js';
import { validateIcon, iconFrame } from './icons.js';
import { planDelete, referenceReport } from './native-delete.js';
import { planMove, planDrop, layerTree, arrangeInfo, arrangeUnit, moveReport, stackZ, resolveOrder } from './native-layers.js';
import { planDuplicate, buildClone, usedShapeIds } from './native-duplicate.js';
import { createIdLedger, parseId } from './identity.js'; // (E1) the ledger of issued ids: a number is never issued twice, see js/model/identity.js
import { createHistory } from './history.js';
// (Native N6-A: rotation and flip maths, pure)
import { ownForRotation, ownForFlip, sameOwn, roundDeg, drawn as drawnOf } from './transform.js';

const E = 12700;
const num = (v) => typeof v === 'number' && Number.isFinite(v);

/** Linear part [a, b, c, d] (x' = a x + c y, y' = b x + d y) of the parent child space -> slide matrix of a placed element, or null when the scene has not placed it. */
export function parentLinear(e) {
  if (!e?.world?.matrix || !e.xfrm) return null;
  const Lm = localMatrix(e.xfrm); const det = Lm[0] * Lm[3] - Lm[1] * Lm[2];
  if (!num(det) || det === 0) return null;
  // Lm^-1 (linear part), then M = W * Lm^-1 (the translations do not matter for a delta)
  const inv = [Lm[3] / det, -Lm[1] / det, -Lm[2] / det, Lm[0] / det, 0, 0];
  const W = e.world.matrix; const M = mul([W[0], W[1], W[2], W[3], 0, 0], inv);
  return [M[0], M[1], M[2], M[3]];
}

/** Native N6-A: whether an element can be turned and flipped: a drawn, placed shape, picture or connector of the slide (an element of the file, a copy of one, or one made in the preview). Groups, alternate-content wrappers, tables, charts and other frames are not (PowerPoint does not rotate a table or a chart either). */
export function isRotatable(e) {
  return !!e && e.origin === 'slide' && !e.deleted && ['sp', 'pic', 'cxnSp'].includes(e.tag) && ['shape', 'image', 'line'].includes(e.kind) && !!e.world && !!e.xfrm;
}

/** A move in slide space (points) -> the same move in the element's parent coordinate space (EMU), or null when that space has no inverse (see the header). */
export function toLocalDelta(e, dxPt, dyPt) {
  const L = parentLinear(e); if (!L) return null;
  const [a, b, c, d] = L; const det = a * d - b * c;
  const n = Math.hypot(a, b) * Math.hypot(c, d);
  if (!num(det) || !(n > 0) || Math.abs(det) <= 1e-12 * n) return null;
  const sx = dxPt * E; const sy = dyPt * E;
  const out = { dx: (d * sx - c * sy) / det, dy: (-b * sx + a * sy) / det };
  return num(out.dx) && num(out.dy) ? out : null;
}

const copy = (r) => ({ ...r, slideDelta: { ...r.slideDelta }, localDelta: { ...r.localDelta }, origin: { ...r.origin }, position: { ...r.position } });
const copyRo = (r) => ({ ...r, origin: { ...r.origin } });
const copyRz = (r) => ({ ...r, slideFrame: { ...r.slideFrame }, scale: { ...r.scale }, origin: { ...r.origin }, extent: { ...r.extent }, localShift: { ...r.localShift }, position: { ...r.position } });
const EPS = 1e-6; // points: float noise of a size that went through the pointer and back
const copyAdded = (r) => ({ ...r, ...(r.paras ? { paras: r.paras.map((p) => ({ ...p })) } : {}), ...(r.vb ? { vb: [...r.vb] } : {}), ...(r.ids ? { ids: [...r.ids] } : {}), ...(r.rels ? { rels: r.rels.map((x) => ({ ...x })) } : {}) });
const copyTx = (r) => ({ ...r, paras: r.paras.map((p) => ({ ...p, runs: p.runs.map((x) => ({ ...x })), ...(p.fill ? { fill: { ...p.fill } } : {}) })) });
/** The text of an element with a text record applied: new paragraph / run objects, `e.text` itself is never written. Without a record it IS `e.text`. */
function textWithRecord(e, rec) {
  if (!e || !e.text || !rec) return e ? e.text : null;
  return {
    ...e.text,
    paras: e.text.paras.map((p, pi) => {
      const pr = rec.paras.find((x) => x.p === pi); if (!pr) return p;
      let runs = p.runs;
      if (pr.runs.length) runs = p.runs.map((r, ri) => { const c = pr.runs.find((x) => x.r === ri); return c && !r.br && r.text === c.was ? { ...r, text: c.text } : r; });
      if (pr.fill && p.defRun && p.runs.length === 0) runs = [{ ...p.defRun, text: pr.fill.text, fill: true }];
      return runs === p.runs ? p : { ...p, runs };
    }),
  };
}
/**
 * The text of an element with a text record applied (as before 3.2.6-A) and, when `styleRec` (a style record, Phase 3.2.6-A) carries text properties, those applied to every run and to the default
 * run of each paragraph, as NEW objects. `size` is nominal: the run's `sz` becomes size * the stored fontScale, the same scale the resolver put into the file's runs. Without a style record the result is
 * exactly what it was before.
 */
export function effectiveText(e, rec, styleRec) {
  const t = textWithRecord(e, rec);
  const st = styleRec && styleRec.text;
  if (!t || !t.paras || !st) return t;
  const fs = fontScaleOf(t);
  const tr = (r) => {
    if (r.br) return r;
    const o = { ...r };
    if (st.color != null && !r.link) { o.hex = st.color; o.alpha = 1; }
    if (st.size != null) o.sz = st.size * fs;
    if (st.font != null) o.font = st.font;
    if (st.b != null) o.b = st.b;
    if (st.i != null) o.i = st.i;
    return o;
  };
  return { ...t, paras: t.paras.map((p) => ({ ...p, runs: p.runs.map(tr), ...(p.defRun ? { defRun: tr(p.defRun) } : {}) })) };
}

// ---------- style edits (Phase 3.2.6-A) ----------
const HEX = /^#?([0-9a-f]{6})$/i;
const SIZE_MIN = 1; const SIZE_MAX = 4000; // the range of <a:rPr sz> (100..400000 hundredths of a point)
const SIZE_TOL = 0.1; // points: the resolver rounds a run's size to 0.1 after scaling it, so a nominal size recovered from it can be off by a little
const TEXT_KEYS = ['color', 'size', 'font', 'b', 'i'];
const copySt = (r) => ({ ...r, ...(r.text ? { text: { ...r.text } } : {}), ...(r.fill ? { fill: { ...r.fill } } : {}), ...(r.line ? { line: { ...r.line } } : {}), was: { ...(r.was.text ? { text: { ...r.was.text } } : {}), ...(r.was.fill ? { fill: { ...r.was.fill } } : {}), ...(r.was.line ? { line: { ...r.was.line } } : {}) } });
const plain = (v) => v !== null && typeof v === 'object' && !Array.isArray(v);
const fontScaleOf = (t) => { const s = t && t.body && t.body.fontScale; return num(s) && s > 0 ? s : 1; };
const hexOf = (v) => { const m = typeof v === 'string' ? HEX.exec(v) : null; return m ? m[1].toUpperCase() : null; };
const sizeOf = (v) => (num(v) && v >= SIZE_MIN && v <= SIZE_MAX ? Math.round(v * 100) / 100 : null);
const fontOf = (v) => { if (typeof v !== 'string') return null; const t = v.trim(); return t && t.length <= 100 && t[0] !== '+' && !/[\u0000-\u001f\u007f"'\\<>&]/.test(t) ? t : null; };
const alphaOne = (a) => (a == null ? 1 : a) >= 0.9999;
const styleOf = (e) => e.style || { fill: { type: 'none' }, line: { type: 'none' }, shadow: null };

/** The runs a text style edit reaches in the FILE's text: every run, and the default run of a paragraph that has none. */
function textTargets(e) {
  const out = [];
  for (const p of e.text.paras) { let any = false; for (const r of p.runs) if (!r.br) { any = true; out.push(r); } if (!any && p.defRun) out.push(p.defRun); }
  return out;
}
/** What the file has for each text property: { n, color: { n, value }, size, font, b, i } where value is what every affected run has, null when they differ. */
function fileText(e) {
  const rs = textTargets(e); const fs = fontScaleOf(e.text);
  const common = (list, eq) => ({ n: list.length, value: list.length && list.every((v) => eq(v, list[0])) ? list[0] : null });
  const same = (a, b) => a === b;
  return {
    n: rs.length,
    color: common(rs.filter((r) => !r.link).map((r) => (r.hex ? String(r.hex).toUpperCase() : null)), same),
    size: common(rs.map((r) => (num(r.sz) ? Math.round((r.sz / fs) * 100) / 100 : null)), (a, b) => a != null && b != null && Math.abs(a - b) < SIZE_TOL),
    font: common(rs.map((r) => (r.font ? String(r.font) : null)), (a, b) => a != null && b != null && a.toLowerCase() === b.toLowerCase()),
    b: common(rs.map((r) => !!r.b), same), i: common(rs.map((r) => !!r.i), same),
  };
}
/** Merge `patch` into the old record's sections and check every value. Returns { ok: true, text, fill, line, set } or { ok: false, reason: 'invalid' }; nothing is changed. */
function parsePatch(patch, old) {
  const bad = { ok: false, reason: 'invalid' };
  if (!plain(patch)) return bad;
  const keys = Object.keys(patch); if (!keys.length || keys.some((k) => k !== 'text' && k !== 'fill' && k !== 'line')) return bad;
  const out = { ok: true, text: old && old.text ? { ...old.text } : {}, fill: old && old.fill ? { ...old.fill } : null, line: old && old.line ? { ...old.line } : null, set: { text: false, fill: false, line: false } };
  if ('text' in patch && patch.text !== undefined) {
    const t = patch.text;
    if (t === null) out.text = {};
    else {
      if (!plain(t)) return bad; const tk = Object.keys(t); if (!tk.length || tk.some((k) => !TEXT_KEYS.includes(k))) return bad;
      for (const k of tk) {
        const v = t[k];
        if (v === undefined) continue;
        if (v === null) { delete out.text[k]; continue; }
        const x = k === 'color' ? hexOf(v) : k === 'size' ? sizeOf(v) : k === 'font' ? fontOf(v) : typeof v === 'boolean' ? v : null;
        if (x === null) return bad;
        out.text[k] = x; out.set.text = true;
      }
    }
  }
  for (const k of ['fill', 'line']) {
    if (!(k in patch) || patch[k] === undefined) continue;
    const v = patch[k];
    if (v === null) { out[k] = null; continue; }
    if (!plain(v) || Object.keys(v).length !== 1 || !('hex' in v)) return bad;
    const x = hexOf(v.hex); if (x === null) return bad;
    out[k] = { hex: x }; out.set[k] = true;
  }
  return out;
}

const STYLE_WORDS = { color: 'text colour', size: 'text size', font: 'font', b: 'bold', i: 'italic' };
/** The name of a style change for the history: 'Reset style' when every part of the patch reverts, 'Change <what>' for one property, 'Change style' for several (anything malformed is just 'Change style'). */
export function styleLabel(patch) {
  if (!plain(patch)) return 'Change style';
  const names = []; let set = false;
  if (plain(patch.text)) for (const k of TEXT_KEYS) if (k in patch.text && patch.text[k] != null) { names.push(STYLE_WORDS[k]); set = true; }
  if (plain(patch.fill)) { names.push('fill colour'); set = true; }
  if (plain(patch.line)) { names.push('outline colour'); set = true; }
  return !set ? 'Reset style' : names.length === 1 ? `Change ${names[0]}` : 'Change style';
}

/** The style of an element with a style record applied: the resolved fill / line with the edited colour (new objects; `e.style` itself is never written). Without a record it IS `e.style`. */
export function effectiveStyle(e, rec) {
  if (!e) return null;
  if (!rec || (!rec.fill && !rec.line)) return e.style;
  const st = styleOf(e);
  return {
    ...st,
    fill: rec.fill ? { type: 'solid', hex: rec.fill.hex, alpha: 1 } : st.fill,
    line: rec.line ? { ...st.line, type: 'solid', hex: rec.line.hex, alpha: 1 } : st.line,
    shadow: st.shadow ? { ...st.shadow } : st.shadow,
    ...(st.glow ? { glow: { ...st.glow } } : {}),
  };
}

/** A new, empty edit-state. */
export function createEditState(opts = {}) {
  const moves = new Map(); // element id -> record
  const resizes = new Map(); // element id -> resize record (Phase 3.2.4-B)
  const rotations = new Map(); // element id -> rotation / flip record (Native N6-A): the element's own rot / flipH / flipV after the edit, with the file's values (origin)
  const texts = new Map(); // element id -> text record (Phase 3.2.5-B)
  const styles = new Map(); // element id -> style record (Phase 3.2.6-A)
  const added = new Map(); // element id -> record of a new text box (Phase 3.2.7-A) or shape (3.2.7-B): { id, part, xmlId, kind, name, x, y, w, h (EMU), paras: [{ text, rtl }] (text boxes only) }; the element's own content, see js/model/textbox.js
  const deleted = new Map(); // element id -> record of an ORIGINAL element deleted in the preview (Native N2, see the header): { id, part, slideIndex, xmlId, tag, kind, name, parentId, role, cause }
  const stacks = new Map(); // level key -> record of a reordered level (Native N3, see the header): { key, part, slideIndex, parentId, orig, order }
  const ledger = createIdLedger(opts.idLedger); // E1: every shape id and relationship id ever issued on this deck. NOT one of the SLOTS: Undo / Redo, removal and clear() never give a number back
  let version = 0; // counts every change of the content, so "nothing was written" is checkable
  /** The record of a new element on the slide of `scene` (shared by addElement and addIcon): a free xml id above every id of the slide and of the elements made on it, the frame from `frameOf(n)` (n = how many were made on this slide), and the fields from `extra(xmlId)` ({ name, ... }). */
  const makeAdded = (scene, kind, frameOf, extra) => {
    if (!scene || !scene.byId || !scene.part || !(scene.width > 0) || !(scene.height > 0)) return { ok: false, reason: 'no-slide' };
    const used = [...scene.byId.keys()].map((k) => Number(String(k).split('#').pop())).filter(Number.isFinite); // (every element the scene walked, those made earlier included)
    const mine = [...added.values()].filter((r) => r.part === scene.part);
    const xmlId = ledger.next(scene.part, Math.max(1, ...used, ...mine.map((r) => Number(r.xmlId)), ...mine.flatMap((r) => r.ids || []))); // (a copy of an original element holds several shapes: Native N4) E1: and above every id ever issued on the slide
    ledger.issue(scene.part, xmlId);
    const rec = { id: `${scene.part}#${xmlId}`, part: scene.part, xmlId, kind, ...extra(xmlId), ...frameOf(mine.length) };
    added.set(rec.id, rec); version++;
    return { ok: true, id: rec.id, box: copyAdded(rec) };
  };

  // ---- Native N3: the records of reordered levels ----
  const sk = (part, parentId) => `${part}::${parentId == null ? '' : parentId}`;
  const sameList = (a, b) => a.length === b.length && a.every((k, i) => k === b[i]);
  const addedIdsOf = (part) => [...added.values()].filter((r) => r.part === part).map((r) => r.id);
  const savedOf = (part) => (parentId) => { const r = stacks.get(sk(part, parentId)); return r ? r.order : null; };
  const goneOf = (part) => new Set([...deleted.values()].filter((r) => r.part === part).map((r) => r.id));
  /** Keep `order` (the complete list of a level, lowest first) as the record of that level, or drop the record when it equals the order the level has without one. */
  const keepStack = (part, slideIndex, parentId, orig, order) => {
    const key = sk(part, parentId); const fileOrder = parentId == null ? orig.concat(addedIdsOf(part)) : orig;
    if (sameList(order, fileOrder)) stacks.delete(key); else stacks.set(key, { key, part, slideIndex, parentId: parentId == null ? null : parentId, orig: orig.slice(), order: order.slice() });
  };
  /** Rebuild `added` so the records of `part` are in the order of `ids` (the same record objects; other slides' records keep their places). */
  const orderAdded = (part, ids) => { const all = [...added.values()]; let k = 0; const rebuilt = all.map((r) => (r.part === part ? added.get(ids[k++]) : r)); added.clear(); for (const r of rebuilt) added.set(r.id, r); };
  const copyStack = (r) => ({ ...r, orig: [...r.orig], order: [...r.order] });

  // ---- Native N5: snapshots and the history (see the UNDO / REDO paragraph of the header) ----
  const SLOTS = ['moves', 'resizes', 'texts', 'styles', 'added', 'deleted', 'stacks', 'rotations'];
  const maps = { moves, resizes, texts, styles, added, deleted, stacks, rotations };
  const frozen = new WeakSet();
  /** Freeze a record and everything inside it (once): a record that a snapshot holds can never be changed behind the history's back. */
  const seal = (o) => { if (o === null || typeof o !== 'object' || frozen.has(o)) return o; frozen.add(o); Object.freeze(o); for (const k of Object.keys(o)) seal(o[k]); return o; };
  /** The whole content as an immutable snapshot: one Map per slot, the same (sealed) records, the same order. */
  const capture = () => { const s = {}; for (const k of SLOTS) { const m = new Map(); for (const [id, r] of maps[k]) m.set(id, seal(r)); s[k] = m; } return Object.freeze(s); };
  /** Put the content back to a snapshot: every map is emptied and filled again in the snapshot's order. The content version moves forward (never back), so anything built from the old content is built again. */
  const restore = (snap) => { for (const k of SLOTS) { const m = maps[k]; m.clear(); for (const [id, r] of snap[k]) m.set(id, r); } version++; };
  /** Whether two snapshots hold the same content, in the same order (a record that was replaced by an equal one is the same). */
  const sameSnap = (a, b) => {
    if (a === b) return true;
    for (const k of SLOTS) {
      const x = a[k]; const y = b[k]; if (x.size !== y.size) return false;
      const ix = x.entries(); const iy = y.entries();
      for (let n = 0; n < x.size; n++) { const [kx, vx] = ix.next().value; const [ky, vy] = iy.next().value; if (kx !== ky) return false; if (vx !== vy && JSON.stringify(vx) !== JSON.stringify(vy)) return false; }
    }
    return true;
  };
  const history = createHistory({ capture, restore, same: sameSnap, ...(opts.historyLimit ? { limit: opts.historyLimit } : {}), ...(opts.now ? { now: opts.now } : {}), ...(opts.coalesceMs != null ? { coalesceMs: opts.coalesceMs } : {}) });

  // ---- Native N6-A: rotation helpers (the records themselves are in `rotations`) ----
  const ownFile = (e) => (e.xfrmFile ? { ...e.xfrmFile } : { rot: e.xfrm.rot || 0, flipH: !!e.xfrm.flipH, flipV: !!e.xfrm.flipV }); // the element's own values in the FILE (a scene built with a record keeps them in xfrmFile)
  const ownNow = (e) => { const r = rotations.get(e.id); return r ? { rot: r.rot, flipH: !!r.flipH, flipV: !!r.flipV } : ownFile(e); }; // ... and as they are NOW (the record decides, not whatever scene the caller holds)
  /** The parent's linear part and the element's own size, or null when the parent cannot be inverted. */
  const rotCtx = (e) => {
    const L = parentLinear(e); if (!L) return null;
    const [a, b, c, d] = L; const det = a * d - b * c; const n = Math.hypot(a, b) * Math.hypot(c, d);
    if (!num(det) || !(n > 0) || Math.abs(det) <= 1e-12 * n) return null;
    return { L, w: e.xfrm.w, h: e.xfrm.h };
  };
  /** Keep (or drop, when it is the file again: within 0.002 degree, which is as exact as a skewed parent's maths gets) the record for the own values `own`; null = the maths found no solution. */
  const keepRotation = (scene, e, own) => {
    if (!own) return { ok: false, reason: e.world && e.xfrm ? (rotCtx(e) ? 'unsolvable' : 'singular') : 'unplaced' };
    const file = ownFile(e); const id = e.id;
    if (sameOwn(own, file, 2e-3)) { const had = rotations.delete(id); if (had) version++; return { ok: true, edit: null, changed: had }; }
    const rec = { id, part: e.part, slideIndex: scene.index, parentId: e.parentId || null, kind: e.kind, posSource: e.posSource, origin: file, rot: roundDeg(own.rot), flipH: !!own.flipH, flipV: !!own.flipV };
    const old = rotations.get(id);
    const same = !!old && sameOwn(old, rec) && sameOwn(old.origin, file);
    if (!same) { rotations.set(id, rec); version++; }
    return { ok: true, edit: copyRo(rotations.get(id)), changed: !same };
  };

  const api = {
    /**
     * Keep the COMPLETED move of one element: `dx` / `dy` is its total offset from the file position in slide points (the preview offset). Replaces an earlier record of the same
     * element; a zero offset removes it (the element is back at its file position). Returns { ok: true, edit, changed } (edit is null for the zero offset) or { ok: false, reason }.
     * Nothing is changed when it is refused.
     */
    commit(scene, id, dx, dy) {
      const e = scene?.byId?.get(id);
      if (!e || e.origin !== 'slide' || e.kind === 'group' || e.kind === 'alt') return { ok: false, reason: 'not-movable' };
      if (deleted.has(id)) return { ok: false, reason: 'deleted' };
      if (!num(dx) || !num(dy)) return { ok: false, reason: 'invalid' };
      if (!dx && !dy) { const had = moves.delete(id); if (had) version++; return { ok: true, edit: null, changed: had }; }
      const local = toLocalDelta(e, dx, dy);
      if (!local) return { ok: false, reason: e.world && e.xfrm ? 'singular' : 'unplaced' };
      const origin = { x: e.xfrm.x, y: e.xfrm.y };
      const rec = {
        id, part: e.part, slideIndex: scene.index, parentId: e.parentId || null, kind: e.kind, posSource: e.posSource,
        slideDelta: { dx, dy }, localDelta: local, origin, position: { x: origin.x + local.dx, y: origin.y + local.dy },
      };
      const old = moves.get(id);
      const same = old && old.slideDelta.dx === dx && old.slideDelta.dy === dy && old.origin.x === origin.x && old.origin.y === origin.y;
      if (!same) { moves.set(id, rec); version++; }
      return { ok: true, edit: copy(moves.get(id)), changed: !same };
    },
    /**
     * Keep the COMPLETED resize of one element (Phase 3.2.4-B): `frame` = { w, h, tx, ty } is the frame the drag preview draws, in slide points (see the header); null (or a frame equal to the file's)
     * removes the record, the element is back at its file size. It replaces an earlier record of the same element. Returns { ok: true, edit, changed } (edit is null for no resize) or
     * { ok: false, reason }, and nothing is changed when it is refused. The size limits are checked here as well as in the drag (MIN_PT / FLAT_PT / MAX_TIMES), so a frame the drag could never have
     * produced is not kept: 'not-resizable' (not a drawn slide element, or a group), 'invalid' (not finite, negative), 'too-small', 'too-large', 'flat-axis' (an axis the file gives flat was changed),
     * 'singular' / 'unplaced' (as for a move: the parent space cannot be inverted / the scene did not place the element).
     */
    commitResize(scene, id, frame) {
      const e = scene?.byId?.get(id);
      if (!e || e.origin !== 'slide' || e.kind === 'group' || e.kind === 'alt') return { ok: false, reason: 'not-resizable' };
      if (deleted.has(id)) return { ok: false, reason: 'deleted' };
      if (frame == null) { const had = resizes.delete(id); if (had) version++; return { ok: true, edit: null, changed: had }; }
      if (!['w', 'h', 'tx', 'ty'].every((k) => num(frame[k])) || frame.w < 0 || frame.h < 0) return { ok: false, reason: 'invalid' }; // a flat axis (a line's zero height) is 0 and valid; a scaled axis is checked against the limits below
      const W = e.world;
      if (!W || !e.xfrm) return { ok: false, reason: 'unplaced' };
      const fw = W.w / E; const fh = W.h / E; const flatW = !(fw >= FLAT_PT); const flatH = !(fh >= FLAT_PT);
      const sameAsFile = (Math.abs(frame.w - fw) < SAME_PT && Math.abs(frame.h - fh) < SAME_PT && Math.abs(frame.tx) < SAME_PT && Math.abs(frame.ty) < SAME_PT);
      if (sameAsFile) { const had = resizes.delete(id); if (had) version++; return { ok: true, edit: null, changed: had }; }
      if (!num(fw) || !num(fh)) return { ok: false, reason: 'unplaced' };
      if ((flatW && Math.abs(frame.w - fw) > EPS) || (flatH && Math.abs(frame.h - fh) > EPS)) return { ok: false, reason: 'flat-axis' };
      if ((!flatW && frame.w < Math.min(MIN_PT, fw) - EPS) || (!flatH && frame.h < Math.min(MIN_PT, fh) - EPS)) return { ok: false, reason: 'too-small' };
      if (frame.w > Math.max(MAX_TIMES * (scene.width / E), fw) + EPS || frame.h > Math.max(MAX_TIMES * (scene.height / E), fh) + EPS) return { ok: false, reason: 'too-large' };
      const sx = flatW ? 1 : frame.w / fw; const sy = flatH ? 1 : frame.h / fh;
      const shift = toLocalDelta(e, frame.tx, frame.ty);
      if (!shift) return { ok: false, reason: 'singular' };
      const origin = { x: e.xfrm.x, y: e.xfrm.y, w: e.xfrm.w, h: e.xfrm.h };
      const extent = { w: origin.w * sx, h: origin.h * sy };
      if (!num(extent.w) || !num(extent.h) || extent.w < 0 || extent.h < 0) return { ok: false, reason: 'invalid' };
      const rec = {
        id, part: e.part, slideIndex: scene.index, parentId: e.parentId || null, kind: e.kind, posSource: e.posSource,
        slideFrame: { w: frame.w, h: frame.h, tx: frame.tx, ty: frame.ty }, scale: { sx, sy }, origin, extent, localShift: shift,
        position: { x: origin.x + shift.dx - (extent.w - origin.w) / 2, y: origin.y + shift.dy - (extent.h - origin.h) / 2 },
      };
      const old = resizes.get(id); const o = old && old.slideFrame;
      const same = old && o.w === frame.w && o.h === frame.h && o.tx === frame.tx && o.ty === frame.ty && old.origin.x === origin.x && old.origin.y === origin.y && old.origin.w === origin.w && old.origin.h === origin.h;
      if (!same) { resizes.set(id, rec); version++; }
      return { ok: true, edit: copyRz(resizes.get(id)), changed: !same };
    },
    /** A copy of the resize record of an element, or null. */
    getResize(id) { const r = resizes.get(id); return r ? copyRz(r) : null; },
    hasResize(id) { return resizes.has(id); },
    /**
     * Keep the COMPLETED text edit of one element (Phase 3.2.5-B): `draft` = { paras: [ { p, runs: [ { r, text } ], fill? } ] } is the TOTAL text change since the file (the changed runs only; `fill` = text for an empty
     * paragraph). Entries that equal the file's text are dropped; a draft with nothing left removes the record (the element is back at the file's text). Returns { ok: true, edit, changed } (edit is null for
     * no change) or { ok: false, reason } with nothing changed: 'not-editable' (not a slide text shape), 'invalid' (an index, a type or a run that is not there, a `fill` for a paragraph that has runs or no default run).
     */
    commitText(scene, id, draft) {
      const e = scene?.byId?.get(id);
      if (!e || e.origin !== 'slide' || e.tag !== 'sp' || e.kind !== 'shape' || !e.text || !e.text.paras) return { ok: false, reason: 'not-editable' };
      if (deleted.has(id)) return { ok: false, reason: 'deleted' };
      if (!draft || !Array.isArray(draft.paras)) return { ok: false, reason: 'invalid' };
      const out = [];
      for (const dp of draft.paras) {
        const p = e.text.paras[dp && dp.p]; if (!p || !Number.isInteger(dp.p) || !Array.isArray(dp.runs)) return { ok: false, reason: 'invalid' };
        const runs = []; const seen = new Set();
        for (const dr of dp.runs) {
          const r = p.runs[dr && dr.r]; if (!r || r.br || !Number.isInteger(dr.r) || typeof dr.text !== 'string' || seen.has(dr.r)) return { ok: false, reason: 'invalid' };
          seen.add(dr.r); if (dr.text !== r.text) runs.push({ r: dr.r, text: dr.text, was: r.text });
        }
        let fill = null;
        if (dp.fill != null) {
          const t = typeof dp.fill === 'string' ? dp.fill : dp.fill.text;
          if (typeof t !== 'string' || p.runs.length !== 0 || !p.defRun) return { ok: false, reason: 'invalid' };
          if (t !== '') fill = { text: t };
        }
        if (runs.length || fill) out.push({ p: dp.p, runs: runs.sort((a, b) => a.r - b.r), ...(fill ? { fill } : {}) });
      }
      out.sort((a, b) => a.p - b.p);
      if (!out.length) { const had = texts.delete(id); if (had) version++; return { ok: true, edit: null, changed: had }; }
      const rec = { id, part: e.part, slideIndex: scene.index, paras: out };
      const old = texts.get(id); const same = old && JSON.stringify(old.paras) === JSON.stringify(rec.paras);
      if (!same) { texts.set(id, rec); version++; }
      return { ok: true, edit: copyTx(texts.get(id)), changed: !same };
    },
    /** A copy of the text record of an element, or null. */
    getText(id) { const r = texts.get(id); return r ? copyTx(r) : null; },
    hasText(id) { return texts.has(id); },
    /** Copies of the text records of one slide part. */
    textsForSlide(part) { return [...texts.values()].filter((r) => r.part === part).map(copyTx); },
    listTexts() { return [...texts.values()].map(copyTx); },
    /** Forget the text edit of one element (it has the file's text again; a move or a resize of it stays). */
    discardText(id) { if (texts.delete(id)) version++; },
    /** The text of an element with its committed text edit applied (new objects; the scene is not written): see effectiveText. */
    effectiveText(e) { return effectiveText(e, e ? texts.get(e.id) : null); },
    /**
     * Keep the style edit of one element (Phase 3.2.6-A): `patch` = { text?: { color?, size?, font?, b?, i? }, fill?: { hex }, line?: { hex } }, see the header. A value sets, null reverts, a value
     * equal to the file's is not kept, and an element whose record ends up empty has none. Returns { ok: true, edit, changed } (edit = a copy of the record, null when none is left) or
     * { ok: false, reason } with NOTHING changed: 'not-styleable' (not a plain slide shape or connector line), 'invalid' (a malformed patch or value), 'no-text' (a text property for an element
     * with no run to hold it), 'no-color-target' (a text colour for text that is only hyperlinks), 'no-fill-target' (a fill for a connector line), 'picture-fill' (a fill for a shape whose
     * fill is a picture), 'no-outline' (a line colour for an element whose outline is not solid or is not there). Reverting (null) is always allowed for a styleable element.
     */
    commitStyle(scene, id, patch) {
      const e = scene?.byId?.get(id);
      const shape = e && e.origin === 'slide' && e.tag === 'sp' && e.kind === 'shape'; const connector = e && e.origin === 'slide' && e.tag === 'cxnSp' && e.kind === 'line';
      if (!shape && !connector) return { ok: false, reason: 'not-styleable' };
      if (deleted.has(id)) return { ok: false, reason: 'deleted' };
      const old = styles.get(id) || null;
      const p = parsePatch(patch, old); if (!p.ok) return p;
      const st = styleOf(e);
      if (p.set.text) {
        const hasText = shape && e.text && Array.isArray(e.text.paras) && textTargets(e).length > 0;
        if (!hasText) return { ok: false, reason: 'no-text' };
        if (patch.text && patch.text.color != null && fileText(e).color.n === 0) return { ok: false, reason: 'no-color-target' };
      }
      if (p.set.fill) { if (connector) return { ok: false, reason: 'no-fill-target' }; if (st.fill && st.fill.type === 'image') return { ok: false, reason: 'picture-fill' }; }
      if (p.set.line && !(st.line && st.line.type === 'solid')) return { ok: false, reason: 'no-outline' };
      // what the file has, for the properties that stay: a value equal to it is dropped
      const text = {}; const wasText = {}; let ft = null;
      for (const k of TEXT_KEYS) {
        if (!(k in p.text)) continue;
        ft ||= shape && e.text && e.text.paras ? fileText(e) : null;
        const fv = ft ? ft[k].value : null; const v = p.text[k];
        const eq = fv != null && (k === 'size' ? Math.abs(fv - v) < SIZE_TOL : k === 'font' ? String(fv).toLowerCase() === v.toLowerCase() : fv === v);
        if (!eq) { text[k] = v; wasText[k] = fv; }
      }
      const fill = p.fill && !(st.fill && st.fill.type === 'solid' && hexOf(st.fill.hex) === p.fill.hex && alphaOne(st.fill.alpha)) ? { hex: p.fill.hex } : null;
      const line = p.line && !(st.line && st.line.type === 'solid' && hexOf(st.line.hex) === p.line.hex && alphaOne(st.line.alpha)) ? { hex: p.line.hex } : null;
      const rec = { id, part: e.part, slideIndex: scene.index };
      if (Object.keys(text).length) rec.text = TEXT_KEYS.filter((k) => k in text).reduce((o, k) => ({ ...o, [k]: text[k] }), {});
      if (fill) rec.fill = fill; if (line) rec.line = line;
      if (!rec.text && !rec.fill && !rec.line) { const had = styles.delete(id); if (had) version++; return { ok: true, edit: null, changed: had }; }
      rec.was = {};
      if (rec.text) rec.was.text = TEXT_KEYS.filter((k) => k in rec.text).reduce((o, k) => ({ ...o, [k]: wasText[k] }), {});
      if (fill) rec.was.fill = { type: st.fill ? st.fill.type : 'none', hex: st.fill && st.fill.hex ? String(st.fill.hex).toUpperCase() : null, alpha: st.fill && st.fill.alpha != null ? st.fill.alpha : 1 };
      if (line) rec.was.line = { hex: st.line && st.line.hex ? String(st.line.hex).toUpperCase() : null, alpha: st.line && st.line.alpha != null ? st.line.alpha : 1 };
      const same = old && JSON.stringify(old) === JSON.stringify(rec);
      if (!same) { styles.set(id, rec); version++; }
      return { ok: true, edit: copySt(styles.get(id)), changed: !same };
    },
    /** A copy of the style record of an element, or null. */
    getStyle(id) { const r = styles.get(id); return r ? copySt(r) : null; },
    hasStyle(id) { return styles.has(id); },
    /** Copies of the style records of one slide part. */
    stylesForSlide(part) { return [...styles.values()].filter((r) => r.part === part).map(copySt); },
    listStyles() { return [...styles.values()].map(copySt); },
    /** Forget the style edit of one element (it has the file's style again; a move, a resize and a text edit of it stay). */
    discardStyle(id) { if (styles.delete(id)) version++; },
    /** The style (fill, line, shadow) of an element with its committed style edit applied (new objects; the scene is not written): see effectiveStyle. */
    effectiveStyle(e) { return effectiveStyle(e, e ? styles.get(e.id) : null); },
    /** The text of an element with its committed text edit AND its committed text style applied (new objects). `effectiveText(e)` above is unchanged: text edit only. */
    effectiveStyledText(e) { return effectiveText(e, e ? texts.get(e.id) : null, e ? styles.get(e.id) : null); },
    /** Copies of the resize records of one slide part. */
    resizesForSlide(part) { return [...resizes.values()].filter((r) => r.part === part).map(copyRz); },
    /** Copies of every resize record, in the order the elements were first resized. */
    listResizes() { return [...resizes.values()].map(copyRz); },
    /** Forget the resize of one element (it is back at its file size; a move of it stays). */
    discardResize(id) { if (resizes.delete(id)) version++; },
    /**
     * The own frame an element has once its committed move and resize are applied: { id, part, slideIndex, parentId, x, y, w, h, origin, moved, resized } in EMU in the parent space (x, y = its <a:off>;
     * w, h = its <a:ext>, or null when the element is not resized: the file's stays), or null when it has neither. Rotation and flips are not part of it: they stay as the file has them.
     */
    frame(id) {
      const m = moves.get(id); const r = resizes.get(id); if (!m && !r) return null;
      const base = r || m; const o = r ? r.origin : { x: m.origin.x, y: m.origin.y }; // a move-only element keeps its own <a:ext> (w, h null): the file has it, the record does not
      const w = r ? r.extent.w : null; const h = r ? r.extent.h : null;
      const dx = (m ? m.localDelta.dx : 0) + (r ? r.localShift.dx : 0); const dy = (m ? m.localDelta.dy : 0) + (r ? r.localShift.dy : 0);
      return { id, part: base.part, slideIndex: base.slideIndex, parentId: base.parentId, x: o.x + dx - (r ? (w - o.w) / 2 : 0), y: o.y + dy - (r ? (h - o.h) / 2 : 0), w, h, origin: { ...o }, moved: !!m, resized: !!r };
    },
    /** A copy of the record of an element, or null. */
    get(id) { const r = moves.get(id); return r ? copy(r) : null; },
    // ---- Native N6-A: rotation and flip ----
    /**
     * Keep the COMPLETED rotation of one element: `deg` is the angle it is DRAWN at, in degrees clockwise (the angle of the frame the outline and the rotation handle follow), 0 to 360. The record holds what the file's own
     * <a:xfrm rot> would need (`rot`, 0.001 degree), converted through the element's parents (a rotated, flipped or scaled group, any depth), with its own flips as they are and the file's values (`origin`). An angle that
     * draws the element as the file does removes the record; `null` does too. Works for the elements of the file, copies of them and elements made in the preview alike. Returns { ok: true, edit, changed } (edit is null
     * for no record) or { ok: false, reason }: 'not-rotatable' (a group, a table, a chart, a master / layout shape ...), 'deleted', 'invalid', 'unplaced', 'singular' (a parent space that cannot be inverted), 'unsolvable'.
     * Nothing is changed on a refusal.
     */
    commitRotation(scene, id, deg) {
      const e = scene?.byId?.get(id);
      if (!isRotatable(e)) return { ok: false, reason: deleted.has(id) ? 'deleted' : 'not-rotatable' };
      if (deleted.has(id)) return { ok: false, reason: 'deleted' };
      if (deg !== null && !num(deg)) return { ok: false, reason: 'invalid' };
      return keepRotation(scene, e, deg === null ? ownFile(e) : (() => { const c = rotCtx(e); return c ? ownForRotation(c.L, ownNow(e), c.w, c.h, deg) : null; })());
    },
    /**
     * Mirror one element about its centre (Native N6-A): axis 'h' = left to right, 'v' = top to bottom, in SLIDE space (whatever the element's own rotation and its parents' are), like PowerPoint's Flip Horizontal /
     * Vertical: the own flipH / flipV is toggled and the own rotation turned so the drawn result is the mirror image. Flipping twice is the file again (the record goes). Returns as commitRotation, plus 'bad-axis'.
     */
    commitFlip(scene, id, axis) {
      const e = scene?.byId?.get(id);
      if (axis !== 'h' && axis !== 'v') return { ok: false, reason: 'bad-axis' };
      if (!isRotatable(e)) return { ok: false, reason: deleted.has(id) ? 'deleted' : 'not-rotatable' };
      if (deleted.has(id)) return { ok: false, reason: 'deleted' };
      const c = rotCtx(e);
      return keepRotation(scene, e, c ? ownForFlip(c.L, ownNow(e), c.w, c.h, axis) : null);
    },
    /** Whether an element of `scene` can be rotated and flipped (see isRotatable; a deleted element cannot). */
    canRotate(scene, id) { const e = scene?.byId?.get(id); return isRotatable(e) && !deleted.has(id); },
    /** A copy of the rotation record of an element, or null. */
    getRotation(id) { const r = rotations.get(id); return r ? copyRo(r) : null; },
    hasRotation(id) { return rotations.has(id); },
    /** Copies of the rotation records of one slide part, in the order they were made. */
    rotationsFor(part) { return [...rotations.values()].filter((r) => r.part === part).map(copyRo); },
    listRotations() { return [...rotations.values()].map(copyRo); },
    /** Forget the rotation and flips of one element (it is drawn as the file has it again). */
    discardRotation(id) { if (rotations.delete(id)) version++; },
    has(id) { return moves.has(id) || resizes.has(id) || texts.has(id) || styles.has(id) || deleted.has(id) || rotations.has(id); },
    /** Copies of the records of one slide part (e.g. 'ppt/slides/slide1.xml'). */
    forSlide(part) { return [...moves.values()].filter((r) => r.part === part).map(copy); },
    /** Copies of every record, in the order the elements were first moved. */
    list() { return [...moves.values()].map(copy); },
    // NEW TEXT BOXES (Phase 3.2.7-A). A record here is a text box that does not exist in the file: its frame and its text ARE the record (textBoxElement() turns it into the shape the scene walks), so the
    // box's own text edits replace `paras` and never make a text record; its moves, resizes and styles are ordinary records over its id. discard(id) and reset() leave the box itself (and its text) where it is.
    /** Make a new element on the slide of `scene`: an empty text box ('textbox') or a shape ('rect', 'roundRect', 'ellipse', 'line', 'arrow', Phase 3.2.7-B): { ok: true, id, box } with the record's copy. The xml id is above every id of the slide and of the elements already made on it. */
    addElement(scene, kind = 'textbox') {
      if (!ADDED_KINDS.includes(kind)) return { ok: false, reason: 'bad-kind' };
      return makeAdded(scene, kind, (n) => (kind === 'textbox' ? defaultFrame(scene.width, scene.height, n) : shapeFrame(kind, scene.width, scene.height, n)), (xmlId) => ({ name: `${KIND_LABEL[kind]} ${xmlId - 1}`, ...(kind === 'textbox' ? { paras: [{ text: '', rtl: false }] } : {}) }));
    },
    addTextBox(scene) { return this.addElement(scene, 'textbox'); },
    /**
     * Make an icon of the Element Library on the slide of `scene` (Phase 3.2.7-C): `icon` = { id, label, vb: [w, h], d } (an SVG path in a view box, see validateIcon). The record keeps the path, so it is
     * the icon's whole "file": js/model/textbox.js turns it into a shape with a custom geometry, which is moved, resized and recoloured like any shape. Returns { ok: true, id, box } or { ok: false, reason }
     * ('bad-icon' for anything validateIcon refuses, 'no-slide').
     */
    addIcon(scene, icon) {
      const v = validateIcon(icon); if (!v) return { ok: false, reason: 'bad-icon' };
      return makeAdded(scene, ICON_KIND, (n) => iconFrame(v.vb, scene.width, scene.height, n), (xmlId) => ({ name: `${v.label} ${xmlId - 1}`, icon: v.id, label: v.label, vb: v.vb, d: v.d }));
    },
    /**
     * Duplicate an element made in the preview (Phase 3.2.7-D): a text box, a shape or an icon. The copy is a NEW record made by the same code as every new element (makeAdded: a free xml id, a name `Label n`), with
     * the original's own content (its text, or its icon path), the frame the original has NOW (its record frame with its committed move and resize applied: see frame()) moved down and to the right by 4% of the
     * slide's shorter side (up and to the left instead when that would leave the slide), and a copy of its committed style (fill, outline, text style). The copy has no move or resize record of its own and the
     * original is not touched. An element of the file is never duplicated, and neither is a text box with no text. Returns { ok: true, id, box, from, offset: { dx, dy } (EMU) } or { ok: false, reason }
     * with NOTHING changed: 'not-added' (not an element made in the preview), 'wrong-slide' (`scene` is another slide than the element's), 'no-slide', 'empty-text-box'.
     */
    duplicateAdded(scene, id) {
      const r = added.get(id); if (!r) return { ok: false, reason: 'not-added' };
      if (r.kind === CLONE_KIND) return this.duplicateNative(scene, id); // (Native N4: a copy of an original element is copied like an original element)
      if (!scene || !scene.part || !(scene.width > 0) || !(scene.height > 0)) return { ok: false, reason: 'no-slide' };
      if (scene.part !== r.part) return { ok: false, reason: 'wrong-slide' };
      if (r.kind === 'textbox' && isBlankText(r.paras.map((p) => p.text))) return { ok: false, reason: 'empty-text-box' };
      const fr = this.frame(id); const w = fr && fr.w != null ? fr.w : r.w; const h = fr && fr.h != null ? fr.h : r.h; const x = fr ? fr.x : r.x; const y = fr ? fr.y : r.y;
      const d = Math.max(1, Math.round(Math.min(scene.width, scene.height) * 0.04));
      const dx = x + d + w <= scene.width ? d : -d; const dy = y + d + h <= scene.height ? d : -d;
      const label = r.kind === ICON_KIND ? r.label : KIND_LABEL[r.kind];
      const own = r.kind === 'textbox' ? { paras: r.paras.map((p) => ({ ...p })) } : r.kind === ICON_KIND ? { icon: r.icon, label: r.label, vb: [...r.vb], d: r.d } : {};
      const m = makeAdded(scene, r.kind, () => ({ x: Math.round(x + dx), y: Math.round(y + dy), w: Math.round(w), h: Math.round(h) }), (xmlId) => ({ name: `${label} ${xmlId - 1}`, ...own }));
      if (!m.ok) return m;
      const st = styles.get(id); if (st) styles.set(m.id, { ...copySt(st), id: m.id });
      const ro = rotations.get(id); if (ro) rotations.set(m.id, { ...copyRo(ro), id: m.id }); // Native N6-A: the copy is turned / flipped like the original
      return { ok: true, id: m.id, box: m.box, from: id, offset: { dx, dy } };
    },
    /**
     * Native N4: duplicate ANY element of the slide of `scene`: an element made in the preview (duplicateAdded, as before) or an ORIGINAL element of the file / a copy of one (duplicateNative). Reads and writes nothing else.
     */
    duplicateElement(scene, id) { return added.has(id) ? this.duplicateAdded(scene, id) : this.duplicateNative(scene, id); },
    /**
     * Native N4: copy an ORIGINAL element (see the NATIVE DUPLICATION paragraph of the header and js/model/native-duplicate.js). Returns { ok: true, id (the copy: the new record), box (a copy of the record), from, unit (the element that was copied: the wrapper
     * group of a picture that sits alone in one), viaGroup (the unit is such a wrapper), selectId (the new id of the element the person had selected: the copied picture inside the copied wrapper; the copy itself for a group), map (old scene id -> new scene id for every copied element), offset: { dx, dy }
     * (EMU), dropped: { connections }, count } or { ok: false, reason, detail? } with NOTHING changed: 'no-slide' and native-duplicate.js's reasons, plus 'clone-failed' (the XML of the copy could not be made safely).
     */
    duplicateNative(scene, id) {
      if (!scene || !scene.byId || !scene.part || !(scene.width > 0) || !(scene.height > 0)) return { ok: false, reason: 'no-slide' };
      const plan = planDuplicate(scene, id, { gone: goneOf(scene.part) }); if (!plan.ok) return plan;
      const u = scene.byId.get(plan.unit); const leaf = u.kind !== 'group';
      // the frame the unit has NOW (the file's, with its committed move and resize), in slide EMU
      let f;
      const ro = leaf ? rotations.get(u.id) : null; // Native N6-A: a turned / flipped element is copied turned / flipped (its record's own values are written into the copy's <a:xfrm>)
      if (!plan.nested) { const xf = u.xfrm; const fr = leaf ? this.frame(u.id) : null; f = { x: fr ? fr.x : xf.x, y: fr ? fr.y : xf.y, w: fr && fr.w != null ? fr.w : xf.w, h: fr && fr.h != null ? fr.h : xf.h, rot: ro ? ro.rot : xf.rot || 0, ...(ro ? { flipH: ro.flipH, flipV: ro.flipV, attrs: true } : {}) }; }
      else { // inside another group: the frame it is drawn with at the slide's own level
        const W = u.world; const m = leaf ? moves.get(u.id) : null; const r = leaf ? resizes.get(u.id) : null;
        const cx = W.cx + E * ((m ? m.slideDelta.dx : 0) + (r ? r.slideFrame.tx : 0)); const cy = W.cy + E * ((m ? m.slideDelta.dy : 0) + (r ? r.slideFrame.ty : 0));
        const w = r ? r.slideFrame.w * E : W.w; const h = r ? r.slideFrame.h * E : W.h;
        const L = ro ? parentLinear(u) : null; const dd = L ? drawnOf(L, ro, u.xfrm.w, u.xfrm.h) : null; // (with a record: the drawn rotation it gives, whatever scene the caller holds)
        f = { x: cx - w / 2, y: cy - h / 2, w, h, rot: dd ? dd.rot : W.rot, flipH: dd ? dd.flipX : W.flipX, flipV: false, attrs: true };
      }
      // offset: 4% of the shorter side down and right, up and left instead when the frame (its rotated bounds) would leave the slide
      const t = (f.rot * Math.PI) / 180; const bw = Math.abs(f.w * Math.cos(t)) + Math.abs(f.h * Math.sin(t)); const bh = Math.abs(f.w * Math.sin(t)) + Math.abs(f.h * Math.cos(t));
      const d = Math.max(1, Math.round(Math.min(scene.width, scene.height) * 0.04));
      const dx = f.x + f.w / 2 + bw / 2 + d <= scene.width ? d : -d; const dy = f.y + f.h / 2 + bh / 2 + d <= scene.height ? d : -d;
      f = { ...f, x: f.x + dx, y: f.y + dy };
      // a shape id above every id of the slide (the file's, the elements made in the preview, the shapes inside earlier copies) and relationship ids above every id the slide's relationships and the earlier copies use
      const used = usedShapeIds(scene);
      const mine = [...added.values()].filter((r) => r.part === scene.part);
      for (const r of mine) { used.add(Number(r.xmlId)); for (const n of r.ids || []) used.add(n); }
      const firstId = ledger.next(scene.part, Math.max(1, ...used)); // (E1: and above every id ever issued on the slide)
      const taken = new Set(scene.rels && scene.rels.keys ? scene.rels.keys() : []); for (const r of mine) for (const x of r.rels || []) taken.add(x.rid);
      let top = ledger.relHigh(scene.part); for (const k of taken) { const m = /^rId(\d+)$/.exec(k); if (m) top = Math.max(top, Number(m[1])); } // (E1: and above every relationship id ever issued on the slide)
      const label = u.kind === 'group' ? 'Group' : u.kind === 'image' ? 'Picture' : u.kind === 'line' ? 'Connector' : 'Shape';
      const name = `${String(u.name || '').replace(/\s*\d+$/, '').trim() || label} ${firstId - 1}`;
      let built; try { built = buildClone(scene, plan, { firstId, newRid: () => `rId${++top}`, frame: f, name }); } catch (err) { return { ok: false, reason: 'clone-failed' }; }
      const rec = { id: `${scene.part}#${built.ids[0]}`, part: scene.part, xmlId: built.ids[0], kind: CLONE_KIND, name, xml: built.xml, ids: built.ids, rels: built.rels, from: id };
      if (added.has(rec.id) || !built.rels.every((x) => !taken.has(x.rid))) return { ok: false, reason: 'clone-failed' };
      added.set(rec.id, rec); // nothing above changed anything: from here on the copy is committed
      for (const n of built.ids) ledger.issue(scene.part, n); for (const x of built.rels) { const m = /^rId(\d+)$/.exec(x.rid); if (m) ledger.issueRel(scene.part, Number(m[1])); } // (E1)
      for (const [old, nid] of built.map) { // what was edited in the preview travels with the shapes (the unit's own move and resize are in its frame already)
        const tx = texts.get(old); if (tx) texts.set(nid, { ...copyTx(tx), id: nid });
        const st = styles.get(old); if (st) styles.set(nid, { ...copySt(st), id: nid });
        if (old === u.id) continue;
        const mv = moves.get(old); if (mv) moves.set(nid, { ...copy(mv), id: nid, parentId: built.map.get(mv.parentId) || mv.parentId });
        const rz = resizes.get(old); if (rz) resizes.set(nid, { ...copyRz(rz), id: nid, parentId: built.map.get(rz.parentId) || rz.parentId });
        const rr = rotations.get(old); if (rr) rotations.set(nid, { ...copyRo(rr), id: nid, parentId: built.map.get(rr.parentId) || rr.parentId }); // Native N6-A
      }
      for (const sr of [...stacks.values()]) { // the order of the children inside a copied group
        if (sr.part !== scene.part || sr.parentId == null || !built.map.has(sr.parentId)) continue;
        const to = (list) => list.filter((k) => built.map.has(k)).map((k) => built.map.get(k));
        keepStack(scene.part, scene.index, built.map.get(sr.parentId), to(sr.orig), to(sr.order));
      }
      version++;
      return { ok: true, id: rec.id, box: copyAdded(rec), from: id, unit: plan.unit, viaGroup: plan.viaGroup, selectId: built.map.get(id) || rec.id, map: Object.fromEntries(built.map), offset: { dx, dy }, dropped: { ...built.dropped }, count: built.ids.length };
    },
    /** A text box made in the preview (not a shape): the ones with text of their own. */
    /** What typing into an EMPTY new text box looks like: the default run of its first paragraph with the style record applied ({ hex, font, rtl, sz, b, i }), or null. */
    addedLook(scene, id) {
      const e = scene && scene.byId ? scene.byId.get(id) : null; if (!e || !this.isAddedText(id) || !e.text) return null;
      const dr = effectiveText(e, null, styles.get(id))?.paras?.[0]?.defRun; if (!dr) return null;
      return { hex: dr.hex || '', font: dr.font, rtl: !!dr.rtl, sz: dr.sz || 0, b: !!dr.b, i: !!dr.i };
    },
    isAddedText(id) { const r = added.get(id); return !!r && r.kind === 'textbox'; },
    isAdded(id) { return added.has(id); },
    getAdded(id) { const r = added.get(id); return r ? copyAdded(r) : null; },
    /** The boxes made on one slide (by part), oldest first. */
    addedFor(part) { return [...added.values()].filter((r) => r.part === part).map(copyAdded); },
    listAdded() { return [...added.values()].map(copyAdded); },
    /**
     * Phase 3.2.7-E: the elements made on one slide (by part) as ids, from the bottom of their stack to the top. This IS the order the scene draws them in (later = higher), see the LAYERS paragraph of the header. The elements of the
     * file are never in it: they are always below.
     */
    layerOrder(part) { return [...added.values()].filter((r) => r.part === part).map((r) => r.id); },
    /**
     * Phase 3.2.7-E: change the stacking order of one element made in the preview, among the elements made on its own slide. `to` = 'front' (topmost), 'back' (lowest), 'forward' (one step up), 'backward' (one step down) or an integer
     * index in layerOrder() (0 = the lowest; the element ends up AT that index). Only the position of the record in the list changes: its id, frame, text, style, move and resize are exactly what they were, other slides and the
     * elements of the file are not touched. Returns { ok: true, changed, id, from, to (indexes before / after), count, order } (`changed` false when it already was there: a step past either end, or the index it has; the content
     * version does not move then) or { ok: false, reason } with NOTHING changed: 'not-added' (not an element made in the preview), 'bad-position' (an unknown word, or an index that is not an integer inside the list).
     */
    reorderAdded(id, to) {
      const rec = added.get(id); if (!rec) return { ok: false, reason: 'not-added' };
      const all = [...added.values()]; const mine = all.filter((r) => r.part === rec.part); const n = mine.length; const from = mine.indexOf(rec);
      const at = to === 'front' ? n - 1 : to === 'back' ? 0 : to === 'forward' ? Math.min(from + 1, n - 1) : to === 'backward' ? Math.max(from - 1, 0) : Number.isInteger(to) && to >= 0 && to < n ? to : null;
      if (at === null) return { ok: false, reason: 'bad-position' };
      const done = (changed, order) => ({ ok: true, changed, id, from, to: at, count: n, order });
      if (at === from) return done(false, mine.map((r) => r.id));
      const next = mine.slice(); next.splice(from, 1); next.splice(at, 0, rec);
      let k = 0; const rebuilt = all.map((r) => (r.part === rec.part ? next[k++] : r)); // (the other slides' records keep their places; the records themselves are the same objects, so a text edit in progress is not cut off)
      added.clear(); for (const r of rebuilt) added.set(r.id, r);
      const sr = stacks.get(sk(rec.part, null)); // Native N3: the slide's level has a record (elements of the file were arranged): the element goes right above / below the one that now is next to it among the added ones
      if (sr) {
        const order = resolveOrder(sr.order, sr.orig.concat(next.map((r) => r.id))).filter((k) => k !== id); const at2 = order.indexOf(mine[at].id);
        order.splice(at > from ? at2 + 1 : at2, 0, id); keepStack(rec.part, sr.slideIndex, null, sr.orig, order);
      }
      version++;
      return done(true, next.map((r) => r.id));
    },
    /**
     * Native N3: change the stacking order of ANY drawn element of the slide of `scene`, one that is in the file or one made in the preview, among the elements that share its level (the slide's own level, or its group): `to` = 'front'
     * (topmost of the level), 'back' (lowest), 'forward' (one step up) or 'backward' (one step down). A step passes the nearest sibling unit that is drawn and visible; deleted, hidden and undrawn siblings are never a step (see
     * js/model/native-layers.js). Only the record of that level changes (and, when an element made in the preview passes another one, the order of the added records, so addedFor() stays their order relative to each other): the
     * file, the parsed documents and the scene are not written, and no other element's frame, text, style, move or resize is touched. Returns { ok: true, changed, id, from, to (indexes in the level's complete list), count, order
     * (that list now), passed (the units gone past), parentId } (`changed` false when there was nothing to pass: the version does not move) or { ok: false, reason } with NOTHING changed: 'no-slide', 'unknown', 'not-slide', 'deleted',
     * 'hidden', 'not-drawn', 'unplaced', 'unsupported', 'bad-position', 'unsafe-structure', 'stale-scene' (see planMove).
     */
    reorderElement(scene, id, to) {
      const part = scene && scene.part;
      const plan = planMove(scene, id, to, { gone: goneOf(part), addedIds: new Set(addedIdsOf(part)), saved: savedOf(part) });
      if (!plan.ok) return plan;
      const out = (order) => ({ ok: true, changed: plan.changed, id, from: plan.from, to: plan.to, count: plan.count, order: order.slice(), passed: plan.passed.slice(), parentId: plan.parentId });
      if (!plan.changed) return out(plan.current);
      const orig = plan.parentId == null ? plan.base.filter((k) => !added.has(k)) : plan.base;
      if (plan.parentId == null) { // elements made in the preview keep their own list equal to their order relative to each other
        const now = plan.next.filter((k) => added.has(k)); if (!sameList(now, addedIdsOf(part))) orderAdded(part, now);
      }
      keepStack(part, scene.index, plan.parentId, orig, plan.next);
      version++;
      return out(plan.next);
    },
    /**
     * Manual Layers: put element `id` of the slide of `scene` right ABOVE (`side` 'above') or right BELOW (`side` 'below') its sibling `target` (a drop on the Layers panel). Only the record of that level changes (and, when elements
     * made in the preview pass each other, the order of the added records, exactly as reorderElement does): the file, the parsed documents and the scene are not written, and nothing else of any element is touched. Returns the
     * same as reorderElement ({ ok: true, changed, id, from, to, count, order, passed, parentId }, `changed` false when it already was there: the version does not move) plus `target` and `side`, or { ok: false, reason } with
     * NOTHING changed: planMove's reasons and 'bad-side', 'self', 'unknown-target', 'other-level', 'target-deleted' (see planDrop).
     */
    placeElement(scene, id, target, side) {
      const part = scene && scene.part;
      const plan = planDrop(scene, id, target, side, { gone: goneOf(part), addedIds: new Set(addedIdsOf(part)), saved: savedOf(part) });
      if (!plan.ok) return plan;
      const out = (order) => ({ ok: true, changed: plan.changed, id, from: plan.from, to: plan.to, count: plan.count, order: order.slice(), passed: plan.passed.slice(), parentId: plan.parentId, target, side });
      if (!plan.changed) return out(plan.current);
      const orig = plan.parentId == null ? plan.base.filter((k) => !added.has(k)) : plan.base;
      if (plan.parentId == null) { const now = plan.next.filter((k) => added.has(k)); if (!sameList(now, addedIdsOf(part))) orderAdded(part, now); }
      keepStack(part, scene.index, plan.parentId, orig, plan.next);
      version++;
      return out(plan.next);
    },
    /** Manual Layers: the rows the Layers panel lists for the slide of `scene` (see layerTree in js/model/native-layers.js): { ok: true, rows } or { ok: false, reason }. Reads only. */
    layerTree(scene) { const part = scene && scene.part; return layerTree(scene, { gone: goneOf(part), addedIds: new Set(addedIdsOf(part)), saved: savedOf(part) }); },
    /** Native N3: what the arrange buttons may offer for element `id` of `scene`: { ok: true, canForward, canBackward, index, count, parentId } or { ok: false, reason } (as reorderElement refuses). Reads only. */
    layerInfo(scene, id) { const part = scene && scene.part; return arrangeInfo(scene, id, { gone: goneOf(part), addedIds: new Set(addedIdsOf(part)), saved: savedOf(part) }); },
    /** Native N3: the stacking order of the slide of `scene` as a z value per element id (a Map), for the renderer and the hit test; EMPTY when no level of this slide was reordered (the scene's own z is then the order). */
    layerZ(scene) { const part = scene && scene.part; if (!part || ![...stacks.values()].some((r) => r.part === part)) return new Map(); return stackZ(scene, savedOf(part)); },
    /** Native N3: copies of the records of the reordered levels of one slide part, in the order they were first made. */
    stacksFor(part) { return [...stacks.values()].filter((r) => r.part === part).map(copyStack); },
    listStacks() { return [...stacks.values()].map(copyStack); },
    hasStack(part, parentId = null) { return stacks.has(sk(part, parentId)); },
    /**
     * Wrapped pictures: the element the four buttons move for the SELECTED element `id`: its wrapper group when it is the only child of one (design-tool exports wrap every picture in a group of its own, and a group cannot
     * be selected on the slide), else `id` itself (arrangeUnit in js/model/native-layers.js). The element never leaves its group: the group moves with it, through reorderElement like any other element. An element that is
     * refused on its own (hidden, deleted, inside alternate content, ...) is returned as it is, so reorderElement gives ITS reason. Reads only.
     */
    arrangeUnit(scene, id) {
      const part = scene && scene.part;
      const own = planMove(scene, id, 'front', { gone: goneOf(part), addedIds: new Set(addedIdsOf(part)), saved: savedOf(part) });
      return own.ok ? arrangeUnit(scene, id) : id;
    },
    /** Wrapped pictures: diagnostics for one button move of `id` (see moveReport in js/model/native-layers.js): the exact refusal reason, or why nothing changes. Reads only. */
    moveReport(scene, id, to) { const part = scene && scene.part; return moveReport(scene, id, to, { gone: goneOf(part), addedIds: new Set(addedIdsOf(part)), saved: savedOf(part) }); },
    /** Replace the text of a box: `texts` = one string per paragraph, exactly as typed (a paragraph's direction follows its first strong letter). Returns { ok, changed, empty } (`empty`: nothing but white space is left). */
    setAddedText(id, texts) {
      const r = added.get(id); if (!r) return { ok: false, reason: 'unknown-box' }; if (r.kind !== 'textbox') return { ok: false, reason: 'not-a-text-box' };
      if (!Array.isArray(texts) || !texts.every((t) => typeof t === 'string')) return { ok: false, reason: 'bad-text' };
      const list = texts.length ? texts : ['']; const paras = list.map((text) => ({ text, rtl: paraRtl(text) }));
      const changed = JSON.stringify(paras) !== JSON.stringify(r.paras);
      if (changed) { added.set(id, { ...r, paras }); version++; } // (the record is replaced, not changed: a snapshot may hold the old one; the Map keeps its place in the order)
      return { ok: true, changed, empty: isBlankText(list) };
    },
    /** Delete a box with everything kept for it (its move, resize and style too). */
    removeAdded(id) {
      const rec = added.get(id); if (!rec || !added.delete(id)) return false; moves.delete(id); resizes.delete(id); texts.delete(id); styles.delete(id); rotations.delete(id);
      if (rec.kind === CLONE_KIND) { // Native N4: everything kept for the shapes INSIDE a copy goes with it (their edits, deletions and the orders of the groups inside it)
        const inner = new Set((rec.ids || []).map((n) => `${rec.part}#${n}`));
        for (const k of inner) { moves.delete(k); resizes.delete(k); texts.delete(k); styles.delete(k); rotations.delete(k); deleted.delete(k); }
        for (const r of [...stacks.values()]) if (r.part === rec.part && r.parentId != null && inner.has(r.parentId)) keepStack(r.part, r.slideIndex, r.parentId, r.orig, r.orig); // (its order becomes the file's order: the record goes, through the one place that writes them)
      }
      const sr = stacks.get(sk(rec.part, null)); // Native N3: it leaves the slide's record too, so an element made later with the same id goes on top, not into the place this one had
      if (sr) keepStack(rec.part, sr.slideIndex, null, sr.orig, sr.order.filter((k) => k !== id));
      version++; return true;
    },
    /**
     * Delete an ORIGINAL element of the slide of `scene` (Native N2; see the header and js/model/native-delete.js). Records the element, everything inside it and every group / alternate-content wrapper it leaves empty, and drops
     * the move, resize, text and style records of all of them. Nothing in the file, the parsed documents or the scene is written: the records are all there is. Returns { ok: true, id, ids (every id recorded by this call, the
     * target first), records (copies) } or { ok: false, reason } with NOTHING changed: 'no-slide', 'added' (an element made in the preview: removeAdded), 'unknown', 'not-slide' (a master / layout shape), 'already', 'not-drawn',
     * 'unplaced' (see planDelete).
     */
    deleteNative(scene, id) {
      if (!scene || !scene.byId || !scene.part) return { ok: false, reason: 'no-slide' };
      if (added.has(id)) return { ok: false, reason: 'added' };
      const gone = new Set([...deleted.values()].filter((r) => r.part === scene.part).map((r) => r.id));
      const plan = planDelete(scene, id, gone); if (!plan.ok) return plan;
      const roots = plan.ids.filter((x) => added.has(x.id)); // Native N4: the last shape inside a copy was deleted: the copy is empty and goes (a copy is an element made in the preview: removeAdded)
      if (roots.length) { for (const x of roots) this.removeAdded(x.id); return { ok: true, id, ids: plan.ids.map((x) => x.id), records: [], removedCopy: true }; }
      const made = [];
      for (const x of plan.ids) {
        if (deleted.has(x.id)) continue;
        const e = scene.byId.get(x.id);
        const rec = { id: x.id, part: e.part, slideIndex: scene.index, xmlId: e.xmlId, tag: e.tag, kind: e.kind, name: e.name, parentId: e.parentId || null, role: x.role, cause: id };
        deleted.set(x.id, rec); made.push(rec.id);
        moves.delete(x.id); resizes.delete(x.id); texts.delete(x.id); styles.delete(x.id); rotations.delete(x.id);
      }
      version++;
      return { ok: true, id, ids: made, records: made.map((k) => ({ ...deleted.get(k) })) };
    },
    /** True when an ORIGINAL element was deleted in the preview (Native N2). */
    isDeleted(id) { return deleted.has(id); },
    /** A copy of the deletion record of an element, or null. */
    getDeleted(id) { const r = deleted.get(id); return r ? { ...r } : null; },
    /** Copies of the deletion records of one slide part, in the order they were made (the element a call deleted first, then what went with it). */
    deletedFor(part) { return [...deleted.values()].filter((r) => r.part === part).map((r) => ({ ...r })); },
    listDeleted() { return [...deleted.values()].map((r) => ({ ...r })); },
    /** What the file still says about the elements deleted on the slide of `scene`: { connectors, animations, rels } (see referenceReport). Read from the file's XML each time, so it is never out of date. */
    deletionReport(scene) { return referenceReport(scene, new Set([...deleted.values()].filter((r) => scene && r.part === scene.part).map((r) => r.id))); },
    /** Forget every edit of one element, its move, its resize, its text and its style (it is back at its file frame, text and style). */
    discard(id) { const a = moves.delete(id); const b = resizes.delete(id); const c = texts.delete(id); const d = styles.delete(id); const f = rotations.delete(id); if (a || b || c || d || f) version++; },
    /** Forget every move, every resize, every text edit and every style edit, and every new text box (the deck is closing). */
    clear() { if (moves.size || resizes.size || texts.size || styles.size || added.size || deleted.size || stacks.size || rotations.size) version++; moves.clear(); resizes.clear(); texts.clear(); styles.clear(); added.clear(); deleted.clear(); stacks.clear(); rotations.clear(); history.clear(); }, // (Native N5: the deck is closing, so its history goes with it; this is the one change that is not a step)
    /** The number of elements that hold a committed move, a committed resize, a committed text edit, a committed style edit or a deletion (Native N2). */
    get size() { return new Set([...moves.keys(), ...resizes.keys(), ...texts.keys(), ...styles.keys(), ...deleted.keys(), ...rotations.keys()]).size; },
    get version() { return version; },
    /** E1: a copy of the ledger of issued ids ({ schema, shapes, rels }, see js/model/identity.js). It only ever grows. */
    idLedger() { return ledger.snapshot(); },
    /** E1: whether the id of an element (`part#12`) was ever issued on this deck by the preview (it may no longer exist: removed, undone, cleared). */
    wasIssued(id) { const q = parseId(id); return !!(q && q.kind === 'xml' && q.suffix === '' && ledger.wasIssued(q.part, q.xmlId)); },
    // E2: contentSnapshot() = the whole content as plain, ordered data: { moves: [[key, record], ...], resizes, texts, styles, added, deleted, stacks, rotations } (JSON copies, nothing shared with the edit-state). Reads only; js/model/patch.js diffs two of these into a patch.
    contentSnapshot() { const o = {}; for (const k of SLOTS) o[k] = [...maps[k]].map(([id, r]) => [id, JSON.parse(JSON.stringify(r))]); return o; }, // E2
    // E2: applyContent(slots, issued, label) puts the content of the NAMED slots to `slots` ({ slotName: [[key, record], ...] }: the complete list of each named slot, in its order; the other slots are not touched) and issues the numbers of `issued`
    // E2: ({ shapes: { part: [n] }, rels: { part: [n] } } or null) to the id ledger (they are never given back). Everything is checked first: a bad argument changes nothing. ONE history step, named `label`. This is how a patch is applied
    // E2: (js/model/commands.js); a record is stored as a plain copy, so what a patch holds is what the state holds. Returns { ok: true, slots: [names] } or { ok: false, reason: 'invalid' }.
    applyContent(slots, issued, label) { // E2
      const bad = { ok: false, reason: 'invalid' }; // E2
      if (!slots || typeof slots !== 'object' || Array.isArray(slots)) return bad; // E2
      const names = Object.keys(slots); // E2
      for (const k of names) { const l = slots[k]; if (!SLOTS.includes(k) || !Array.isArray(l) || !l.every((x) => Array.isArray(x) && x.length === 2 && typeof x[0] === 'string' && x[1] && typeof x[1] === 'object' && !Array.isArray(x[1])) || new Set(l.map((x) => x[0])).size !== l.length) return bad; } // E2
      if (issued != null) { if (typeof issued !== 'object' || Array.isArray(issued) || Array.isArray(issued.shapes) || Array.isArray(issued.rels)) return bad; try { createIdLedger({ schema: 1, shapes: issued.shapes || {}, rels: issued.rels || {} }); } catch { return bad; } } // E2 (checked on a throw-away ledger: nothing is issued unless every number is good)
      history.run(typeof label === 'string' && label ? label : 'Apply patch', () => { // E2
        for (const k of names) { const m = maps[k]; m.clear(); for (const [id, r] of slots[k]) m.set(id, JSON.parse(JSON.stringify(r))); } // E2
        if (issued) { for (const [p, l] of Object.entries(issued.shapes || {})) for (const n of l) ledger.issue(p, n); for (const [p, l] of Object.entries(issued.rels || {})) for (const n of l) ledger.issueRel(p, n); } // E2
        version++; // E2
      }); // E2
      return { ok: true, slots: names }; // E2
    }, // E2
  };

  // Native N5: every method that changes the content is ONE history entry (or part of the entry of the run it is called in). The wrapper keeps `this`, so a method that calls another one (duplicateAdded -> duplicateNative,
  // deleteNative -> removeAdded, addTextBox -> addElement) is still one step. A call that changes nothing records nothing. The page and the controller wrap gestures of several calls in a run of their own (history.run).
  const WORDS = { front: 'Bring to front', back: 'Send to back', forward: 'Bring forward', backward: 'Send backward' };
  const TRACKED = {
    commit: 'Move', commitResize: 'Resize', commitRotation: 'Rotate', commitFlip: (scene, id, axis) => (axis === 'v' ? 'Flip vertical' : 'Flip horizontal'), discardRotation: 'Reset rotation', commitText: 'Edit text', commitStyle: (scene, id, patch) => styleLabel(patch),
    discardText: 'Reset text', discardStyle: 'Reset style', discardResize: 'Reset size', discard: 'Reset element',
    addElement: (scene, kind) => (kind === 'textbox' ? 'Add text box' : 'Add shape'), addTextBox: 'Add text box', addIcon: 'Add icon',
    duplicateAdded: 'Duplicate', duplicateElement: 'Duplicate', duplicateNative: 'Duplicate',
    reorderAdded: (id, to) => WORDS[to] || 'Change layer order', reorderElement: (scene, id, to) => WORDS[to] || 'Change layer order', placeElement: 'Move layer',
    setAddedText: 'Edit text', removeAdded: 'Delete', deleteNative: 'Delete',
  };
  for (const [name, label] of Object.entries(TRACKED)) {
    const raw = api[name];
    api[name] = function tracked(...args) { return history.run(typeof label === 'function' ? label(...args) : label, () => raw.apply(this, args)); };
  }
  /** The history of this edit-state (js/model/history.js): run(label, fn, { meta, coalesce, annul }), undo(), redo(), canUndo, canRedo, undoLabel, redoLabel, subscribe(fn), breakCoalesce(), clear(). */
  api.history = history;
  api.styleLabel = styleLabel; // (the name of a style change, for the controller's run)
  return api;
}

const BY_DECK = new WeakMap();
/** The edit-state of one opened deck (the object parsePptx returned): one per deck for as long as that deck is open, gone with it. */
export function editStateOf(parsed) {
  let s = BY_DECK.get(parsed);
  if (!s) { s = createEditState(); BY_DECK.set(parsed, s); }
  return s;
}
