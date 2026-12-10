// Element selection (Phase 3.2.1), with the move of the selected element on top of it (3.2.3-A preview, 3.2.3-B committed to a temporary edit-state, 3.2.3-C hardening) and the resize of the selected element (3.2.4-A preview, 3.2.4-B committed to the same edit-state); see the sections below.
// It never rotates, edits the text or saves anything, never touches the OOXML or the Scene Model, and adds nothing to the drawn slide until an element is selected (one outline <div> while a
// selection exists, removed again by clear(); the only other traces are a moved element's `translate` and a resized element's `transform`, both put back by reset() / dispose()).
//
// The selected element is identified by its stable Scene Model id (the same string as scene.byId keys and the `data-id` on the drawn element).
//
// What can be selected: every element of the SLIDE that is actually drawn (shape, picture, line, table, and the labelled boxes of charts / SmartArt / OLE).
//   - Groups are not selectable themselves: their children are drawn as separate elements and the child under the pointer is selected.
//   - Master / layout elements are drawn but inert (as in PowerPoint's slide view): clicking them counts as clicking empty space. Full-slide template
//     decoration would otherwise make "click empty space to clear" impossible on most real templates. One line decides this: `selectable()`.
//   - Hidden elements and the non-drawn branch of mc:AlternateContent are not drawn, so they cannot be selected.
//
// Hit-testing asks the browser what is painted at the pointer (document.elementsFromPoint: it already honours rotation, flips, clip paths and the stacking
// order = z-order of the slide). Only painted parts count: a shape's fill and outline, a picture inside its clip geometry, its text frame, its table, the
// labelled box of an undrawn element. The empty corners of an ellipse's frame, the inside of an outline-only shape and a diagonal line's bounding box do not,
// so the element that is visually on top at that point is the one selected. Hairline outlines (a 1 pt line is under 1 px wide) additionally get a small reach
// around the pointer (SLOP), measured against the real path, so lines and connectors can be hit with a mouse and a finger.
//
// While an element is selected its outline carries 8 resize handles and one rotation handle above the top-centre one (Phase 3.2.2-A / B). They are still transparent to input
// (pointer-events none, no listeners of their own, so what is under them is picked exactly as before); the 8 resize handles are found by GEOMETRY instead (3.2.4-A, below); the rotation handle is inert, nothing can be rotated.
//
// A selection is a click or a tap: press and release of the same primary pointer within TAP px, no cancel (a touch that turns into a scroll or pinch is
// cancelled by the browser, a mouse drag that selects text moves too far). Nothing is prevented or captured, so text can still be selected and copied.
//
// MOVE PREVIEW (Phase 3.2.3-A). A press on the ALREADY SELECTED element (the element that is visually on top at the pointer, hairline reach included) that travels more than TAP px
// drags it. The move is a TEMPORARY PREVIEW and nothing else: the Scene Model (scene.byId / e.world), the OOXML and storage are never touched, and nothing is saved.
//   - How: one CSS `translate` (the individual transform property) on the drawn element and on its outline, written through the CSSOM as `calc(var(--u) * dx) calc(var(--u) * dy)`.
//     `translate` is applied OUTSIDE the element's own `transform: rotate()`, so it is a pure move in slide space: rotation, flips (the drawn path is mirrored, not the frame) and group transforms
//     (a group child's `world` is already flattened into slide space) are untouched, and the outline and its 9 handles move with the element for free. The offset is kept in slide POINTS and
//     scaled by --u, so it stays exact at every zoom level, also when the slide is resized during or after the move.
//   - Accuracy: the pointer is converted to slide points (client px / px per point) on press and on every move, so the element follows the pointer exactly at any zoom, also when the page scrolls under a held mouse.
//   - The element's centre is kept inside the slide (a clamp), so an element can always be grabbed again; on its own this is a preview only (without an `edits` option, reset(), dispose() or drawing the slide again undoes it; with one, see 3.2.3-B below). There is no undo control in the UI yet.
//   - Cancel is safe: pointercancel, losing pointer capture, a second finger, a right/middle button, the window losing focus, the primary button released unseen, Escape, or select / clear / dispose mid-drag
//     all put the element back at its position from before this drag. Only a pointerup of the dragging pointer keeps the move.
//   - Touch: the selected element (only) gets `touch-action: none` so a finger drag on it moves it instead of scrolling the page (unselected elements and the slide itself keep `touch-action: auto`).
//     A finger that starts beside a hairline (outside its painted pixels) still scrolls the page and cancels, as before.
//   - Hit-testing follows the moved element: elementsFromPoint honours `translate`, and the hairline test subtracts the offset (nearOutline).
//
// COMMITTED MOVES (Phase 3.2.3-B). With an `edits` option (js/model/edit-state.js) a COMPLETED drag (the pointerup of the dragging pointer, nothing else) is committed to that temporary edit-state, which
// converts the slide-space offset to the parent group's local coordinates. The edit-state is the host's, not this controller's: dispose() only takes the preview off the drawn slide, the committed
// moves stay in the edit-state, and a controller attached to the same slide again (a redraw, another slide and back, another tab and back) draws them where they were left. Cancelling a drag
// never reaches the edit-state, so an earlier committed move is exactly what it was. Still nothing is written to the Scene Model or the OOXML, nothing is saved or exported. reset() is the
// explicit undo: it also forgets the committed moves of this slide. Without `edits` the controller behaves as in 3.2.3-A (a preview that ends with the controller).
//
// STRAY POINTERUP (Phase 3.2.3-C). Only the pointerup of the pointer that pressed counts, as with pointermove. A pointerup of any other pointer (another finger's or pen's release, a release that belongs to a press
// made elsewhere) is ignored: it neither drops a press that is still pending (the drag would never start) nor leaves an open drag without its release (the element would stop following and never be kept or
// committed). The release that does count still decides as before: drag kept (and committed), or click.
//
// RESIZE PREVIEW (Phase 3.2.4-A). A press within reach (HREACH, CSS px, by pointer type) of a visible resize handle of the SELECTED element, travelling more than TAP px, drags that handle. A press
// that does not travel is a click as before (it selects what is under the pointer). The handles stay transparent to input; handleAt() finds the nearest handle centre from their boxes, and
// skips the ones the small-frame rule hides. Like the move it is a TEMPORARY PREVIEW: the Scene Model, the OOXML, the edit-state and storage are never touched, nothing is saved or exported.
//   - Math: the pointer's travel since the press (slide points, so any zoom) is projected on the element's own rotated axes; the dragged edge(s) move by that much, the opposite edge / corner stays
//     (a corner moves both axes, an edge handle one; no aspect lock yet); the size stops at MIN_PT and at MAX_TIMES slide sizes; an axis the file gives under FLAT_PT (a line's zero height) is left alone.
//   - Drawing: the node is not re-laid out, it is STRETCHED: its `transform` becomes `translate(shift) <the rotation the renderer gave it> scale(sx, sy)` (scaled about its centre in its own frame, then
//     turned, then shifted in slide space; the original text is kept in tf0 and put back). Flips live inside the drawing (the svg), group transforms are already in the element's world frame, so both
//     are untouched. Text and pictures are stretched with it; PowerPoint would re-flow the text, which is for the step that commits a resize. The outline gets the resized frame itself (styleOutline)
//     and is not scaled, so the handles keep their screen size. The move `translate` is a separate property and is kept as it is; a move after a resize moves the stretched element.
//   - Cancel is the same as for a move (pointercancel, lost capture, a second finger, another button, blur, Escape, select / clear / dispose): the frame goes back to the size from before this drag, an earlier kept
//     (and committed) resize stays. Without an `edits` option a kept resize stays until reset() or dispose() and is not drawn again by the next controller (3.2.4-A); with one, see 3.2.4-B below.
//   - Cursor: hovering a handle sets the matching resize cursor on the slide and on the selected node (turned with the element's rotation). Touch: a finger that starts on a handle must not scroll the
//     page, and half of each handle is outside the element, so a non-passive `touchstart` listener cancels the scroll for touches that start within reach of a handle.
//   - Hit-testing follows the stretched element: elementsFromPoint honours the transform, the hairline test maps the pointer back to the file frame (nearOutline, sizeOf).
//
// COMMITTED RESIZES (Phase 3.2.4-B). With an `edits` option a COMPLETED resize (the pointerup of the dragging pointer, nothing else) is committed to the same temporary edit-state as a move: finishDrag() hands
// the frame the preview draws ({ w, h, tx, ty } in slide points) to edits.commitResize(), which converts it to the element's own <a:off> / <a:ext> in its PARENT coordinate space (a group's rotation, flips and
// non-uniform scale undone, through any number of nested groups) and checks the size limits again (js/model/resize-limits.js). If the edit-state refuses it the drag counts as cancelled, so the slide never shows a
// size the edit-state does not hold. A controller attached to the slide again (a redraw, another slide and back, another tab and back) draws the committed resizes before anything is selected, exactly as it
// draws the committed moves. Cancelling a resize never reaches the edit-state, so an earlier committed resize is exactly what it was. The drawing code (placeSize, styleOutline) is the preview code of 3.2.4-A
// and does not know the edit-state: only finishDrag() and the restore on attach do. Still nothing is written to the Scene Model or the OOXML (the scene keeps its file frames and `xfrm`s, the XML its original
// text), nothing is saved or exported. reset() is the explicit undo and also forgets the committed resizes of this slide; dispose() only takes the preview off the drawn slide.
//
// TEXT EDIT MODE (Phase 3.2.5-A; kept in the edit-state by 3.2.5-B). Double-clicking (a mouse; a pen or a finger: two taps within 350 ms and 24 px) the selected element, or beginEdit(), makes its drawn text editable in place when
// js/render/text-edit.js says the element is eligible (a text shape of the slide, no resize, no field, no vertical text, one column); otherwise `onEdit` reports why. While editing, this controller stands down
// for that element: no handles, no drag, no resize, the pointer belongs to the text (a press on it keeps the caret). A press anywhere else, select(), clear(), reset(), dispose() or Escape ends the mode and the
// ORIGINAL text DOM is put back; the draft is kept (handed to edits.commitText, the text box drawn again from the edit-state) on every exit except Escape, a structure violation and reset(), and is drawn again
// with the slide on every redraw, like the moves and resizes. Never written to the scene or the XML; this file asks text-edit.js, it does not touch the text itself.
//
// ALIGNMENT & SNAP (Phase 3.2.7-F; extended to the elements of the file by Native N1). The elements of the file (original PPTX elements) and the elements made in the preview (edits.isAdded(id): text boxes, shapes, icons)
//   are treated the same way: any element this controller can select can be snapped, aligned and be a snap target. Nothing is written to the Scene Model or the XML: a snap or an align is just a move.
//   - Snap: while an element is MOVED (not resized), its left / centre / right and top / middle / bottom lines snap onto the lines of the slide (edges and centre) and of every OTHER selectable element of the slide, original or
//     made in the preview, when one is within SNAP_PX screen pixels (so a few points at any zoom); magenta guides (`.sf-guides`, pointer-transparent, removed when the drag ends) show every line it now lies on. The snapped
//     offset is worked out again from the pointer on every move (js/model/align.js has no memory), so the element is never held back: past the threshold it is exactly under the pointer. Holding Alt (live, also pressed or
//     released mid-drag), the `snap` option / setSnap(false) and every cancel path (Escape, pointercancel, ...) switch it off or undo it. The result is committed through the same move commit as any drag. Snap targets are
//     exactly the elements `selectable()` lets through: master / layout elements (inert), groups (their children are the targets), hidden elements and undrawn alternates are never targets. Snapping needs an `edits` option, as the commit does.
//   - align(mode): put the selected element (original or made in the preview) on the slide's left / centre / right / top / middle / bottom. It measures the frame as drawn (boxAt: the file frame + a committed resize + the preview
//     offset, enclosed, so a rotated element is aligned by the box that encloses it), asks js/model/align.js for the shift and applies it through the SAME offsets and the SAME edits.commit as a drag (setOffset + commit; all or
//     nothing), so rendering, selection, layers and edit-state cannot disagree. An original element's move is the edit-state's ordinary move record (converted to its parent group's coordinates), never an XML change.
//   - distribute(axis): equal gaps between the elements MADE IN THE PREVIEW on this slide only (unchanged, not part of Native N1: the original elements are not moved by it).
// UNDO / REDO (Native N5). The controller keeps no history of its own: every gesture that commits to the edit-state runs through `hist(label, id, fn)` = edits.history.run(label, fn, { meta }) (js/model/history.js), so a gesture of several commits
// is ONE step: a move (commit), a resize (commitResize), a text edit when the session ends (setAddedText / commitText), a style change (commitStyle; a colour dragged in a picker passes `{ coalesce: true }` and is merged into one step per element and
// property), an align or a distribute (applyOffsets: several elements, and an all-or-nothing batch that put everything back leaves NO step) and reset() (the discards). The step carries { slide, selBefore, selAfter } so the page can show the slide
// of the step and select the element again. Undo / Redo never reach this controller: the page restores the edit-state and draws the slide again, which attaches a new controller from the restored records (`sizes` / `offsets` are rebuilt from the
// edit-state, not from this controller's memory). Changing the selection ends a colour merge (breakCoalesce).
// STYLES (Phase 3.2.6-C). With an `edits` option this controller is the one place that connects the edit-state's style records (3.2.6-A) to the renderer's handle.setStyle (3.2.6-B): it asks the edit-state what a record is
// and asks the renderer to draw it, and decides neither. Nothing is written to the scene or the XML and nothing is exported (a later stage). The controller has no control of its own; since Native N5 a committed style change is one step of the edit-state's history (see UNDO / REDO below).
//   - style(id, patch) (async) commits the patch to the edit-state (commitStyle) and draws the element's record; it resolves to the commit's result plus { drawn, stale }. A commit that is refused or changes nothing draws nothing.
//     Text edit mode ends first (reason 'style'; its draft is kept like on any exit but Escape) because the draw replaces the text box under the caret.
//   - A controller attached to the slide again (a redraw, another slide and back, another tab and back) draws the committed style records of its slide, after the committed moves, resizes and texts: `ready` resolves when
//     they are drawn. The records are drawn from the edit-state, never from a copy kept here.
//   - reset() forgets the style records of the slide with the other committed edits and puts the file's style back (before, a record was only forgotten for an element that was moved, by discard(), and never redrawn).
//   - Stale draws: every draw of an element is numbered, and the renderer drops an older draw that finishes after a newer one (or after reset()): that draw resolves with `stale: true` and has drawn nothing. While a style is
//     being drawn text edit mode is refused ('style-pending'): the draw would replace the text box the session holds.
//   - dispose() leaves drawn styles as they are, like drawn texts (they are the drawn slide's, not this controller's); the next controller draws them again from the edit-state.
import { MIN_PT, FLAT_PT, MAX_TIMES, SAME_PT } from '../model/resize-limits.js';
import { aabb, alignShift, distributeShifts, snapMove, guidesFor, ALIGN_MODES, SNAP_EPS } from '../model/align.js';
import { textEditability, startTextEdit } from './text-edit.js';
import { startFreeEdit } from './textbox-edit.js'; // Phase 3.2.7-A: the editor of a new text box
import { isBlankText } from '../model/textbox.js';
import { angleAt, snapDeg, roundDeg } from '../model/transform.js';
import { fontStack } from './fonts.js';
const E = 12700;
const SVG_NS = 'http://www.w3.org/2000/svg';
const HANDLES = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']; // Phase 3.2.2-A: the resize handles (positioned by css/render.css); they take no pointer events: a press on one is found by geometry (handleAt, Phase 3.2.4-A)
const TAP = { mouse: 4, pen: 6, touch: 10 }; // max pointer travel (CSS px) between press and release
const SLOP = { mouse: 3, pen: 6, touch: 10 }; // reach around the pointer (CSS px) for hairline outlines
const SNAP_PX = { mouse: 6, pen: 8, touch: 10 }; // Phase 3.2.7-F: how close (CSS px, so the same on screen at every zoom) a dragged element's line must come to a line of the slide or of another element made in the preview to snap onto it
const r3 = (n) => Math.round(n * 1000) / 1000;
const ALIGN_LABEL = { left: 'Align left', hcenter: 'Center horizontally', right: 'Align right', top: 'Align top', vcenter: 'Center vertically', bottom: 'Align bottom' }; // (Native N5: the names of the steps in the history)
const r6 = (n) => Math.round(n * 1e6) / 1e6;
const ZERO = Object.freeze({ dx: 0, dy: 0 });
// Resize (Phase 3.2.4-A). Handle -> direction of the dragged edge(s) in the element's own frame; reach (CSS px) around a handle's centre that a press must be within. The size limits (smallest size MIN_PT;
// an axis the file gives less than FLAT_PT (a line's zero height) cannot be resized by scaling and stays as it is; largest MAX_TIMES slide sizes) live in js/model/resize-limits.js, shared with the edit-state.
const DIRS = { nw: [-1, -1], n: [0, -1], ne: [1, -1], e: [1, 0], se: [1, 1], s: [0, 1], sw: [-1, 1], w: [-1, 0] };
const ANGLE = { e: 0, se: 45, s: 90, sw: 135, w: 180, nw: 225, n: 270, ne: 315 };
const CURSORS = ['ew-resize', 'nwse-resize', 'ns-resize', 'nesw-resize'];
const HREACH = { mouse: 7, pen: 10, touch: 16 };
/** Resize cursor for a handle on an element rotated by `rot` degrees (the handle turns with the element). */
const cursorFor = (k, rot) => CURSORS[((Math.round((((ANGLE[k] + (rot || 0)) % 360) + 360) % 360 / 45) % 8) + 8) % 4];
/** Scale factors [sx, sy] of a resize record against the file frame `W` (a flat axis is never scaled). */
const scaleOf = (W, r) => { const w = W.w / E; const h = W.h / E; return [r && w >= FLAT_PT ? r.w / w : 1, r && h >= FLAT_PT ? r.h / h : 1]; };

/** Ids that may be selected on this slide (see the header). */
const selectable = (scene, handle, id) => {
  const e = scene.byId.get(id); const node = handle.nodes.get(id);
  return !!e && !!node && !node.hidden && !e.deleted && e.origin === 'slide' && e.kind !== 'group' && e.kind !== 'alt'; // (Native N2: an original element deleted in the preview is not drawn, so it has no node; the flag is the second line of defence)
};

/** Slide elements painted at a client point, topmost first, one entry per element: [{ id, z }]. */
function paintedAt(root, handle, scene, x, y) {
  const out = []; const seen = new Set();
  for (const n of root.ownerDocument.elementsFromPoint(x, y)) {
    const owner = n.closest?.('.sf-el');
    if (!owner || !root.contains(owner)) continue;
    const geo = n.closest('.sf-geo');
    // the element's own box only counts for undrawn-content boxes; the bare <svg> box of a shape never does; anything inside (path, image, text, table cell) does
    const painted = n === owner ? owner.classList.contains('sf-opaque') : geo ? n !== geo : true;
    const id = owner.dataset.id;
    if (!painted || seen.has(id) || !selectable(scene, handle, id)) continue;
    seen.add(id); out.push({ id, z: Number(owner.dataset.z) });
  }
  return out;
}

/** Point in slide points -> the element's own frame (origin top-left, unrotated), undoing the rotation the renderer applied to the frame. */
function toFrame(W, px, py) {
  const t = ((W.rot || 0) * Math.PI) / 180; const c = Math.cos(t); const s = Math.sin(t);
  const dx = px - W.cx / E; const dy = py - W.cy / E;
  return [dx * c + dy * s + W.w / E / 2, -dx * s + dy * c + W.h / E / 2];
}

/** Highest element whose hairline outline (a path with an outline and no fill) passes within `reachPx` of the client point, or null. */
function nearOutline(root, handle, scene, x, y, reachPx, offsetOf = () => ZERO, sizeOf = () => null) {
  const r = root.getBoundingClientRect(); const u = r.width / (scene.width / E);
  if (!(u > 0)) return null;
  const px = (x - r.left) / u; const py = (y - r.top) / u; const reach = reachPx / u;
  let best = null; let probe = null;
  try {
    for (const [id, node] of handle.nodes) {
      if (!selectable(scene, handle, id)) continue;
      const e = scene.byId.get(id); const W = e.world;
      const z = Number(node.dataset.z); // (Native N3: the z the element is DRAWN with: the stacking order of the edit-state may differ from the scene's own)
      if (!W || (best && z < best.z)) continue;
      const off = offsetOf(id); // the element may have been moved in the preview: its world frame is where the scene put it, the pointer is tested against where it is drawn
      const rs = sizeOf(id); // ... and may have been resized in the preview: the drawn frame is the file frame scaled about its centre and shifted
      let [fx, fy] = toFrame(W, px - off.dx - (rs ? rs.tx : 0), py - off.dy - (rs ? rs.ty : 0));
      const w = W.w / E; const hh = W.h / E;
      if (rs) { const [kx, ky] = scaleOf(W, rs); fx = (fx - w / 2) / kx + w / 2; fy = (fy - hh / 2) / ky + hh / 2; }
      for (const p of node.querySelectorAll('.sf-geo > path')) {
        if (p.getAttribute('fill') !== 'none' || p.getAttribute('stroke') === 'none') continue;
        const sw = parseFloat(p.getAttribute('stroke-width')) || 0.25;
        const pad = reach + sw / 2 + 1;
        if (fx < -pad || fy < -pad || fx > w + pad || fy > hh + pad) continue;
        // The renderer mirrors the drawing (not the frame) for a horizontal flip: about the centre of its svg box, which is at least 1 pt wide.
        const lx = W.flipX ? Math.max(w, 1) - fx : fx;
        // Exact "within reach of this outline" test on a scratch copy of the path with a wider, undashed, round-capped stroke. The scratch <svg> lives only for
        // this call and is removed again; the drawn elements are not modified.
        if (!probe) { probe = document.createElementNS(SVG_NS, 'svg'); probe.setAttribute('width', '0'); probe.setAttribute('height', '0'); probe.style.position = 'absolute'; probe.style.visibility = 'hidden'; root.append(probe); }
        const q = document.createElementNS(SVG_NS, 'path');
        q.setAttribute('d', p.getAttribute('d')); q.setAttribute('fill', 'none'); q.setAttribute('stroke', '#000'); q.setAttribute('stroke-linecap', 'round'); q.setAttribute('stroke-linejoin', 'round');
        q.setAttribute('stroke-width', String(sw + 2 * reach));
        probe.replaceChildren(q);
        if (q.isPointInStroke(new DOMPoint(lx, fy))) { best = { id, z }; break; }
      }
    }
  } finally { probe?.remove(); }
  return best;
}

/**
 * Attach selection to one rendered slide. `handle` is what renderSlide() returned, `scene` the scene it drew.
 * Returns { id, pick(x, y, pointerType), select(id), clear(), offset(id), reset(), dragging, dispose() }. `onChange(id|null)` fires whenever the selection changes.
 * `onMove({ id, dx, dy, phase })` (Phase 3.2.3-A) fires when a drag starts ('start'), is kept ('end') or is undone ('cancel'); dx / dy are the element's preview offset in slide points.
 * `onEdit({ id, phase, reason?, message? })` (Phase 3.2.5-A) fires when text edit mode starts ('start'), ends ('end', with the reason: escape, outside, select, clear, reset, dispose, blur, structure, api) or is refused ('refused', with a reason code and a message for the status line).
 * `edits` (Phase 3.2.3-B / 3.2.4-B, optional) is the deck's temporary edit-state: completed moves and completed resizes are committed to it and its moves and resizes for this slide are drawn on attach (see the header).
 */
export function attachSelection(handle, scene, { onChange, onMove, onResize, onRotate, onEdit, edits, snap } = {}) {
  const { root } = handle;
  let selected = null; let outline = null; let down = null;
  const offsets = new Map(); // id -> { dx, dy } preview offset in slide points (never written to the scene)
  const sizes = new Map(); // id -> { w, h, tx, ty } resize (Phase 3.2.4-A preview, committed by 3.2.4-B): the frame as drawn, in slide points: size, and the shift of its centre from the file frame's (never written to the scene)
  const tf0 = new Map(); // id -> the `transform` the renderer gave the node (its rotation), put back when the resize preview goes
  const rots = new Map(); // id -> the DRAWN rotation (degrees) of a rotation drag in progress or just kept (Native N6-A: never written to the scene; the host builds the scene again from the edit-state's record)
  let curNow = ''; // resize cursor currently shown
  let editing = null; // { id, session } while the text of the selected element is being edited (Phase 3.2.5-A)
  let lastTap = null; // { id, t, x, y } the last tap of a pen or finger on a selected element: a second one close by is a double tap
  let drag = null; // { id, pid, from: { dx, dy }, hdl, fromSize } while an element is being dragged (hdl: the handle of a resize drag, null for a move)
  const styleSeq = new Map(); // id -> how many style draws of this element were started (a draw whose number is no longer the latest is stale, Phase 3.2.6-C)
  let drawing = 0; // style draws in flight (a record being drawn may wait for a font): text edit mode is refused meanwhile
  let ready = Promise.resolve(); // the style records of this slide drawn on attach (below)
  let disposed = false;
  let snapOn = snap !== false; let guideEl = null; // Phase 3.2.7-F: snapping on / off (the host's switch) and the guide lines drawn while a snapped move is in progress
  const offsetOf = (id) => offsets.get(id) || ZERO;
  const sizeOf = (id) => sizes.get(id) || null;
  /** Native N5: run `fn` as ONE step of the edit-state's history (a gesture that commits several records is still one Undo), with the slide and the selection the page restores on Undo / Redo. `id` = the element the step is about (default: the selection); without a history it just runs. */
  const hist = (label, id, fn, extra) => {
    if (!edits || !edits.history) return fn();
    const sid = id === undefined ? selected : id; const sel = sid == null ? null : { id: sid };
    return edits.history.run(label, fn, { meta: { slide: scene.index, selBefore: sel, selAfter: sel }, ...(extra || {}) });
  };

  /** The id of the element that is visually on top at a client point, or null for empty space. */
  function pick(x, y, pointerType = 'mouse') {
    const type = SLOP[pointerType] ? pointerType : 'mouse';
    const top = paintedAt(root, handle, scene, x, y)[0] || null;
    const near = nearOutline(root, handle, scene, x, y, SLOP[type], offsetOf, sizeOf);
    const hit = near && (!top || near.z > top.z) ? near : top; // an outline within reach wins only when it is above what is exactly under the pointer
    return hit ? hit.id : null;
  }

  function drawOutline(id) {
    // Same frame as the element (copied from the style the renderer gave it, so rotation, scale and resizing follow automatically), at least 6 px thick so a
    // zero-height line still shows, kept centred on the element.
    const n = handle.nodes.get(id).style;
    const o = document.createElement('div'); o.className = 'sf-sel'; o.dataset.for = id; o.setAttribute('aria-hidden', 'true');
    styleOutline(o, id);
    const tr = n.getPropertyValue('translate'); if (tr) o.style.setProperty('translate', tr); // a moved element is selected again: the outline starts where it is drawn
    // 8 handles (corners + edge centres) as children of the outline: they sit at percentages of the same frame, so rotation, scale and zoom follow it for free
    const hs = document.createElement('div'); hs.className = 'sf-sel-h'; hs.setAttribute('aria-hidden', 'true');
    const rot = document.createElement('span'); rot.className = 'sf-rot'; hs.append(rot); // Phase 3.2.2-B: visual rotation handle above the top-centre handle (a stem and a knob; drawn first so the resize handle covers the stem's end)
    for (const k of HANDLES) { const hd = document.createElement('span'); hd.className = 'sf-hdl'; hd.dataset.h = k; hs.append(hd); }
    o.append(hs);
    root.append(o);
    return o;
  }

  /** Frame and rotation of the outline: the node's own (so a rotated or moved element is followed), or, when the element is resized in the preview, the resized frame (the node itself is only scaled by a
   *  `transform`, the outline is not, so its handles keep their screen size). */
  function styleOutline(o, id) {
    const n = handle.nodes.get(id).style; const r = sizes.get(id); const W = scene.byId.get(id)?.world;
    let left = n.left; let top = n.top; let width = n.width; let height = n.height; const tf = rots.has(id) ? `rotate(${r6(rots.get(id))}deg)` : tf0.has(id) ? tf0.get(id) : n.transform;
    if (r && W) { const L2 = (v) => `calc(var(--u) * ${r3(v)})`; width = L2(r.w); height = L2(r.h); left = L2(W.cx / E + r.tx - r.w / 2); top = L2(W.cy / E + r.ty - r.h / 2); }
    const Wd = `max(${width}, 6px)`; const Ht = `max(${height}, 6px)`;
    o.style.width = Wd; o.style.height = Ht;
    o.style.left = `calc(${left} - (${Wd} - ${width}) / 2)`; o.style.top = `calc(${top} - (${Ht} - ${height}) / 2)`;
    if (tf) o.style.transform = tf; else o.style.removeProperty('transform');
  }

  // ---- move preview (Phase 3.2.3-A) ----
  /** Selected element: the cursor says it can be moved, and a finger that starts on it drags it instead of scrolling the page. Undone again when it is no longer selected. */
  function grabbable(id, on) {
    const n = handle.nodes.get(id); if (!n) return;
    if (on) { n.style.touchAction = 'none'; n.style.cursor = 'move'; } else { n.style.removeProperty('touch-action'); n.style.removeProperty('cursor'); }
  }
  /** Draw the preview offset of `id` on its node and on its outline (which has the same frame). No offset: no `translate` at all, so an unmoved element's DOM is untouched. */
  function place(id) {
    const o = offsetOf(id);
    const v = o.dx || o.dy ? `calc(var(--u) * ${r3(o.dx)}) calc(var(--u) * ${r3(o.dy)})` : '';
    for (const n of [handle.nodes.get(id), outline && selected === id ? outline : null]) { if (!n) continue; if (v) n.style.setProperty('translate', v); else n.style.removeProperty('translate'); }
  }
  function setOffset(id, o) { if (o.dx || o.dy) offsets.set(id, { dx: o.dx, dy: o.dy }); else offsets.delete(id); place(id); }
  /** Keep the element's centre inside the slide so it can always be grabbed again. An element whose centre is ALREADY outside when the drag starts (the file has it there, or a resize stretched it there) may not
   *  go further out, but it is not snapped back in either: on each axis the allowed range always contains the offset the drag started from `from` (Phase 3.2.4-C; before, a 10 pt drag could throw it 140 pt). */
  function clampOffset(id, o, from = ZERO) {
    const W = scene.byId.get(id)?.world; if (!W) return o;
    const rs = sizes.get(id); const sw = scene.width / E; const sh = scene.height / E; const cx = W.cx / E + (rs ? rs.tx : 0); const cy = W.cy / E + (rs ? rs.ty : 0); // the centre as drawn (a resized element's centre has shifted)
    const lim = (v, c, size, f) => Math.min(Math.max(size - c, f), Math.max(Math.min(-c, f), v));
    return { dx: lim(o.dx, cx, sw, from.dx), dy: lim(o.dy, cy, sh, from.dy) };
  }

  /** Client px -> slide points on the slide as it is drawn now (any zoom, any scroll), or null while the slide has no size (tab not showing). */
  function slidePt(x, y) {
    const r = root.getBoundingClientRect(); const u = r.width / (scene.width / E);
    return u > 0 ? [(x - r.left) / u, (y - r.top) / u] : null;
  }
  // ---- resize preview (Phase 3.2.4-A) ----
  /** The handle (key of DIRS) whose centre is within reach of a client point, nearest first, or null. A handle hidden by the small-frame rule has no box and is skipped. */
  function handleAt(x, y, type) {
    if (!outline) return null;
    let best = null; let bd = Infinity;
    for (const hd of outline.querySelectorAll('.sf-hdl')) {
      const r = hd.getBoundingClientRect(); if (!(r.width > 0)) continue;
      const dist = Math.hypot(x - (r.left + r.width / 2), y - (r.top + r.height / 2));
      if (dist <= HREACH[type] && dist < bd) { bd = dist; best = hd.dataset.h; }
    }
    return best;
  }
  function setCursor(v) { // the handles are transparent to input, so the resize cursor is set on the slide (and on the selected node, which has its own `move` cursor)
    if (v === curNow) return; curNow = v;
    if (v) root.style.cursor = v; else root.style.removeProperty('cursor');
    const n = selected != null ? handle.nodes.get(selected) : null; if (n) n.style.cursor = v || 'move';
  }
  const rotOf = (id) => scene.byId.get(id)?.world?.rot || 0;
  const frameOf = (id) => { const W = scene.byId.get(id).world; return sizes.get(id) || { w: W.w / E, h: W.h / E, tx: 0, ty: 0 }; };
  /** Draw the resize preview of `id`: its node gets `translate(shift) <its own rotation> scale(sx, sy)` as `transform` (scaled about its centre in its own frame, then turned, then shifted), its outline the resized frame. */
  function placeSize(id) {
    const n = handle.nodes.get(id); if (!n) return;
    const r = sizes.get(id); const W = scene.byId.get(id)?.world; const rt = rots.get(id);
    if ((r || rt !== undefined) && W) {
      if (!tf0.has(id)) tf0.set(id, n.style.transform);
      const base = rt !== undefined ? `rotate(${r6(rt)}deg)` : tf0.get(id); // (Native N6-A: a rotation in progress replaces the rotation the renderer gave the node)
      if (r) { const [kx, ky] = scaleOf(W, r); n.style.transform = `translate(calc(var(--u) * ${r3(r.tx)}), calc(var(--u) * ${r3(r.ty)})) ${base} scale(${r6(kx)}, ${r6(ky)})`.replace(/\s+/g, ' '); }
      else n.style.transform = base;
    } else if (tf0.has(id)) { const t = tf0.get(id); if (t) n.style.transform = t; else n.style.removeProperty('transform'); tf0.delete(id); }
    if (outline && selected === id) styleOutline(outline, id);
  }
  function setSize(id, r) {
    const W = scene.byId.get(id)?.world; if (!W) return;
    const same = !r || (Math.abs(r.w - W.w / E) < SAME_PT && Math.abs(r.h - W.h / E) < SAME_PT && Math.abs(r.tx) < SAME_PT && Math.abs(r.ty) < SAME_PT); // the edit-state's own test (SAME_PT): what is drawn is what it holds
    if (same) sizes.delete(id); else sizes.set(id, { w: r.w, h: r.h, tx: r.tx, ty: r.ty });
    placeSize(id);
  }
  const sizeInfo = (id) => { const W = scene.byId.get(id)?.world; const f = frameOf(id); return { w: f.w, h: f.h, dw: f.w - W.w / E, dh: f.h - W.h / E }; };
  const blockSelect = (e) => e.preventDefault(); // no text selection while an element is being dragged
  // ---- rotation (Native N6-A) ----
  /** The rotation handle (the knob above the top-centre handle) of the selected element, when pressing it may rotate: the edit-state can keep a rotation and the element can be turned. Distance (client px) from a client point to the knob's centre, or null. */
  function knobDist(x, y, type) {
    if (!outline || !edits || !edits.commitRotation || !edits.canRotate || selected == null || !edits.canRotate(scene, selected)) return null;
    const k = outline.querySelector('.sf-rot'); if (!k) return null;
    const r = k.getBoundingClientRect(); if (!(r.width > 0)) return null;
    const d = Math.hypot(x - (r.left + r.width / 2), y - (r.top + r.height / 2));
    return d <= HREACH[type] ? d : null;
  }
  /** What a press at a client point grabs on the selected element: { spin: true } (the knob), { hdl } (a resize handle) or null; the nearer of the two wins where their reaches overlap. */
  function grabAt(x, y, type) {
    const hdl = handleAt(x, y, type); const kd = knobDist(x, y, type);
    if (kd == null) return hdl ? { hdl } : null;
    if (hdl) { const hr = outline.querySelector(`.sf-hdl[data-h="${hdl}"]`)?.getBoundingClientRect(); if (hr && Math.hypot(x - (hr.left + hr.width / 2), y - (hr.top + hr.height / 2)) <= kd) return { hdl }; }
    return { spin: true };
  }
  /** The angle `id` is drawn at, degrees clockwise: the rotation preview when there is one, else the scene's. */
  const drawnRot = (id) => (rots.has(id) ? rots.get(id) : scene.byId.get(id)?.world?.rot || 0);
  function setRot(id, deg) { if (deg == null) rots.delete(id); else rots.set(id, deg); placeSize(id); }
  /** Rotation drag: the element turns by the angle the pointer travelled round its centre since the press; Shift snaps the DRAWN angle to 15 degree steps. */
  function rotateTo(p, shift) {
    const r = drag.spin; const raw = r.start + (angleAt(r.cx, r.cy, p[0], p[1]) - r.a0);
    const deg = shift ? snapDeg(raw) : roundDeg(raw);
    drag.shift = shift; setRot(drag.id, deg);
    onRotate?.({ id: drag.id, rot: deg, phase: 'move' });
  }
  /** Resize drag: the dragged edge(s) follow the pointer's travel since the press, measured in the element's own (rotated) frame; the opposite edge / corner stays where it was. */
  function resizeTo(p, d) {
    const W = scene.byId.get(drag.id)?.world; if (!W) return;
    const f = drag.fromSize || { w: W.w / E, h: W.h / E, tx: 0, ty: 0 };
    const [sx, sy] = DIRS[drag.hdl]; const t = (rotOf(drag.id) * Math.PI) / 180; const c = Math.cos(t); const s = Math.sin(t);
    const dx = p[0] - d.p0[0]; const dy = p[1] - d.p0[1];
    const fx = dx * c + dy * s; const fy = -dx * s + dy * c;
    const w = sx && W.w / E >= FLAT_PT ? Math.min(MAX_TIMES * (scene.width / E), Math.max(Math.min(MIN_PT, f.w), f.w + sx * fx)) : f.w;
    const h = sy && W.h / E >= FLAT_PT ? Math.min(MAX_TIMES * (scene.height / E), Math.max(Math.min(MIN_PT, f.h), f.h + sy * fy)) : f.h;
    const ax = (sx * (w - f.w)) / 2; const ay = (sy * (h - f.h)) / 2;
    setSize(drag.id, { w, h, tx: f.tx + ax * c - ay * s, ty: f.ty + ax * s + ay * c });
  }
  const onKey = (e) => { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); finishDrag(false); } };
  const onBlur = () => finishDrag(false);
  const onAlt = (e) => { if (e.key === 'Shift' && drag && drag.spin && drag.last && down) { follow({ clientX: drag.last.x, clientY: drag.last.y, shiftKey: e.type === 'keydown' }, down); return; } if (e.key === 'Alt' && drag && !drag.spin && !drag.hdl && drag.last && down) { e.preventDefault(); follow({ clientX: drag.last.x, clientY: drag.last.y, altKey: e.type === 'keydown' }, down); } }; // Alt pressed or released mid-drag turns snapping off / on at once (a bare Alt would also wake the browser's menu)
  function beginDrag(d) {
    if (drag || !selected || !d.p0) return false;
    drag = { id: selected, pid: d.id, from: { ...offsetOf(selected) }, hdl: d.hdl || null, fromSize: d.hdl ? sizeOf(selected) : null };
    if (d.spin) { // Native N6-A: a rotation drag turns the element about its drawn centre, relative to where the pointer was pressed
      const W = scene.byId.get(selected).world; const rs = sizes.get(selected); const off = offsetOf(selected);
      const cx = W.cx / E + (rs ? rs.tx : 0) + off.dx; const cy = W.cy / E + (rs ? rs.ty : 0) + off.dy;
      drag.spin = { cx, cy, a0: angleAt(cx, cy, d.p0[0], d.p0[1]), start: drawnRot(selected), from: rots.has(selected) ? rots.get(selected) : null };
      setCursor('grabbing');
    }
    if (drag.hdl) setCursor(cursorFor(drag.hdl, rotOf(selected)));
    try { root.setPointerCapture(d.id); } catch { /* the pointer is already gone: its pointerup / pointercancel will not come, the next event ends the drag */ }
    root.style.userSelect = 'none'; globalThis.getSelection?.()?.removeAllRanges();
    document.addEventListener('keydown', onKey, true); document.addEventListener('selectstart', blockSelect, true); window.addEventListener('blur', onBlur);
    document.addEventListener('keydown', onAlt, true); document.addEventListener('keyup', onAlt, true);
    if (drag.spin) onRotate?.({ id: drag.id, rot: drag.spin.start, phase: 'start' }); else if (drag.hdl) onResize?.({ id: drag.id, ...sizeInfo(drag.id), phase: 'start' }); else onMove?.({ id: drag.id, ...offsetOf(drag.id), phase: 'start' });
    return true;
  }
  /** Put the dragged element where the pointer is (relative to where it was pressed, both measured on the slide as drawn now). */
  function follow(e, d, final = false) {
    const p = drag && slidePt(e.clientX, e.clientY); if (!p) return;
    if (drag.spin) { rotateTo(p, final && drag.shift !== undefined ? drag.shift : !!e.shiftKey); drag.last = { x: e.clientX, y: e.clientY }; return; } // (the release keeps what the last move showed, like Alt for a move)
    if (drag.hdl) { resizeTo(p, d); return; }
    const free = final && drag.free !== undefined ? drag.free : !!e.altKey; // (the release keeps what the last move showed: letting go of Alt a moment before the button must not make the element jump)
    drag.last = { x: e.clientX, y: e.clientY }; drag.free = free;
    const raw = clampOffset(drag.id, { dx: drag.from.dx + p[0] - d.p0[0], dy: drag.from.dy + p[1] - d.p0[1] }, drag.from);
    setOffset(drag.id, snapped(raw, free, d.type));
  }
  /** End the drag. keep = the move / resize stays (pointerup); otherwise the element goes back to where / how it was before this drag. A kept move or resize is committed to the edit-state (when there is
   *  one); if that refuses it (a parent group that cannot be inverted, a frame outside the size limits) the drag counts as cancelled, so the drawn slide never shows a move or size the edit-state does not hold. */
  function finishDrag(keep) {
    if (!drag) return;
    const dr = drag; drag = null; let rotated = null; // (Native N6-A: { rot, changed } for a kept rotation)
    if (dr.spin) {
      const deg = rots.get(dr.id);
      if (keep && edits && edits.commitRotation && deg !== undefined) { const r = hist('Rotate', dr.id, () => edits.commitRotation(scene, dr.id, deg)); if (r.ok) rotated = { rot: deg, changed: !!r.changed }; else keep = false; } else if (keep) keep = false; // (no edit-state: nothing to keep a rotation in)
      if (!keep) setRot(dr.id, dr.spin.from);
    } else if (dr.hdl) {
      if (keep && edits && !hist('Resize', dr.id, () => edits.commitResize(scene, dr.id, sizes.get(dr.id) || null)).ok) keep = false; // no entry in `sizes` = back at the file size: that commit removes the record
      if (!keep) setSize(dr.id, dr.fromSize);
    } else {
      if (keep && edits) { const o = offsetOf(dr.id); if (!hist('Move', dr.id, () => edits.commit(scene, dr.id, o.dx, o.dy)).ok) keep = false; }
      if (!keep) setOffset(dr.id, dr.from);
    }
    setCursor(''); guidesOff();
    try { root.releasePointerCapture(dr.pid); } catch { /* not captured any more */ }
    root.style.removeProperty('user-select');
    document.removeEventListener('keydown', onKey, true); document.removeEventListener('selectstart', blockSelect, true); window.removeEventListener('blur', onBlur);
    document.removeEventListener('keydown', onAlt, true); document.removeEventListener('keyup', onAlt, true);
    down = null;
    if (dr.spin) onRotate?.({ id: dr.id, rot: keep ? rotated.rot : dr.spin.from == null ? scene.byId.get(dr.id)?.world?.rot || 0 : dr.spin.from, phase: keep ? 'end' : 'cancel', changed: keep ? rotated.changed : false });
    else if (dr.hdl) onResize?.({ id: dr.id, ...sizeInfo(dr.id), phase: keep ? 'end' : 'cancel' }); else onMove?.({ id: dr.id, ...offsetOf(dr.id), phase: keep ? 'end' : 'cancel' });
  }

  // ---- alignment & snap (Phase 3.2.7-F) ----
  /** The box (slide points) an element is drawn in right now, or with the preview offset `off` instead of its own: the file frame's centre + the resize shift + the offset, in the resized size, enclosed (AABB). */
  function boxAt(id, off = offsetOf(id)) {
    const W = scene.byId.get(id)?.world; if (!W) return null;
    const r = sizes.get(id);
    return aabb(W.cx / E + (r ? r.tx : 0) + off.dx, W.cy / E + (r ? r.ty : 0) + off.dy, r ? r.w : W.w / E, r ? r.h : W.h / E, W.rot || 0);
  }
  /** Ids of the elements made in the preview on this slide that are drawn, in stacking order (lowest first); none without an edit-state. */
  const madeHere = () => (edits && edits.layerOrder && edits.isAdded ? edits.layerOrder(scene.part).filter((id) => selectable(scene, handle, id)) : []);
  /** Ids of every element of this slide that can be snapped to (Native N1): all the drawn, selectable elements, original or made in the preview (the same `selectable()` rule as selection: no master / layout shape, no group, nothing hidden). */
  const snapIds = () => [...handle.nodes.keys()].filter((id) => selectable(scene, handle, id));
  const slideBox = () => ({ w: scene.width / E, h: scene.height / E });
  function guidesOff() { guideEl?.remove(); guideEl = null; }
  function drawGuides(list) {
    if (!list.length) { guidesOff(); return; }
    if (!guideEl) { guideEl = document.createElement('div'); guideEl.className = 'sf-guides'; guideEl.setAttribute('aria-hidden', 'true'); root.append(guideEl); }
    const L = (v) => `calc(var(--u) * ${r3(v)})`;
    guideEl.replaceChildren(...list.map((g) => {
      const n = document.createElement('div'); n.className = 'sf-guide'; n.dataset.axis = g.axis; n.dataset.at = String(r3(g.at));
      if (g.axis === 'x') { n.style.setProperty('left', L(g.at)); n.style.setProperty('top', L(g.from)); n.style.setProperty('height', L(g.to - g.from)); } else { n.style.setProperty('top', L(g.at)); n.style.setProperty('left', L(g.from)); n.style.setProperty('width', L(g.to - g.from)); }
      return n;
    }));
  }
  /** The offset a move of the dragged element (original or made in the preview) ends at once snapping is applied to `raw` (the offset the pointer asks for, already clamped), and the guides drawn for it. Nothing snaps with snapping
   *  off, with Alt held (`free`), without an edit-state, or for a slide with no size; the targets are the slide and every other selectable element (snapIds); the threshold is SNAP_PX screen pixels. */
  function snapped(raw, free, type) {
    guidesOff();
    if (free || !snapOn || !edits) return raw;
    const r = root.getBoundingClientRect(); const u = r.width / (scene.width / E); if (!(u > 0)) return raw;
    const targets = snapIds().filter((id) => id !== drag.id).map((id) => ({ id, box: boxAt(id) })).filter((t) => t.box);
    const box = boxAt(drag.id, raw); if (!box) return raw;
    const s = snapMove(box, targets, slideBox(), (SNAP_PX[type] || SNAP_PX.mouse) / u);
    const out = s.dx || s.dy ? clampOffset(drag.id, { dx: raw.dx + s.dx, dy: raw.dy + s.dy }, drag.from) : raw;
    drawGuides(guidesFor(boxAt(drag.id, out), targets, slideBox())); // (worked out from where the element really is, so a guide is never drawn for a line it is not on)
    return out;
  }
  /** Apply new TOTAL offsets to several elements at once and commit each as a move (the same commit a drag makes). All or nothing: if the edit-state refuses one, the ones done are put back. Returns { ok: true } or { ok: false, reason }. */
  function applyOffsets(list) {
    const done = [];
    for (const x of list) {
      const was = { ...offsetOf(x.id) }; const r = edits.commit(scene, x.id, x.dx, x.dy);
      if (!r.ok) { for (const d of done.reverse()) { edits.commit(scene, d.id, d.was.dx, d.was.dy); setOffset(d.id, d.was); } return { ok: false, reason: r.reason }; }
      done.push({ id: x.id, was }); setOffset(x.id, { dx: x.dx, dy: x.dy });
    }
    return { ok: true };
  }
  /** Align the selected element (original or made in the preview) to the slide: mode = 'left' | 'hcenter' | 'right' | 'top' | 'vcenter' | 'bottom'. Returns { ok: true, changed, id, mode, dx, dy (slide points) } or { ok: false, reason }
   *  with nothing changed: 'bad-mode', 'no-edit-state', 'nothing-selected', 'busy' (a drag is in progress), 'gone' (a text box made in the preview that held no text was removed), 'refused' (the edit-state or the maths said no). */
  function alignSelected(mode) {
    if (!ALIGN_MODES.includes(mode)) return { ok: false, reason: 'bad-mode' };
    if (!edits || !edits.isAdded || !edits.commit) return { ok: false, reason: 'no-edit-state' };
    if (selected == null) return { ok: false, reason: 'nothing-selected' };
    if (drag) return { ok: false, reason: 'busy' };
    const id = selected; const made = edits.isAdded(id); endEdit('align'); // (a text box being edited keeps its draft; a new one that never got text is removed by the page, so it may be gone)
    if (selected !== id || !scene.byId.has(id) || (made && !edits.isAdded(id))) return { ok: false, reason: 'gone' };
    const box = boxAt(id); const sh = box && alignShift(box, mode, scene.width / E, scene.height / E); if (!sh) return { ok: false, reason: 'refused' };
    if (Math.abs(sh.dx) <= SNAP_EPS && Math.abs(sh.dy) <= SNAP_EPS) return { ok: true, changed: false, id, mode, dx: 0, dy: 0 };
    const o = offsetOf(id); const r = hist(ALIGN_LABEL[mode], id, () => applyOffsets([{ id, dx: o.dx + sh.dx, dy: o.dy + sh.dy }]));
    return r.ok ? { ok: true, changed: true, id, mode, dx: sh.dx, dy: sh.dy } : { ok: false, reason: 'refused' };
  }
  /** Give the elements made in the preview on this slide equal gaps along one axis ('horizontal' | 'vertical'), see js/model/align.js. Returns { ok: true, changed, axis, count, gap } or { ok: false, reason } with nothing
   *  changed: 'bad-axis', 'no-edit-state', 'busy', 'few' (fewer than three elements), 'no-room' (together wider than the span they cover), 'refused'. */
  function distributeMade(axis) {
    if (!edits || !edits.isAdded || !edits.commit) return { ok: false, reason: 'no-edit-state' };
    if (drag) return { ok: false, reason: 'busy' };
    if (axis !== 'horizontal' && axis !== 'vertical') return { ok: false, reason: 'bad-axis' };
    if (madeHere().length < 3) return { ok: false, reason: 'few' };
    endEdit('distribute');
    const ids = madeHere(); if (ids.length < 3) return { ok: false, reason: 'few' };
    const res = distributeShifts(ids.map((id) => ({ id, box: boxAt(id) })), axis);
    if (!res.ok) return { ok: false, reason: res.reason };
    if (!res.changed) return { ok: true, changed: false, axis, count: ids.length, gap: res.gap };
    const hz = axis === 'horizontal';
    const r = hist(hz ? 'Distribute horizontally' : 'Distribute vertically', undefined, () => applyOffsets(res.shifts.filter((x) => Math.abs(x.d) > 1e-9).map((x) => { const o = offsetOf(x.id); return { id: x.id, dx: o.dx + (hz ? x.d : 0), dy: o.dy + (hz ? 0 : x.d) }; })));
    return r.ok ? { ok: true, changed: true, axis, count: ids.length, gap: res.gap } : { ok: false, reason: 'refused' };
  }
  /** Text edit mode (Phase 3.2.5-A): start it for the selected element (`pt` = client point for the caret), or report why not. Returns { ok: true } or { ok: false, reason, message }. */
  function beginEdit(id = selected, pt = null) {
    if (id == null || id !== selected) return { ok: false, reason: 'not-selected', message: 'Select a text shape first.' };
    if (editing) return { ok: true };
    if (drawing) { const v = { ok: false, reason: 'style-pending', message: 'A style change is still being drawn. Try again in a moment.' }; onEdit?.({ id, phase: 'refused', reason: v.reason, message: v.message }); return v; } // (3.2.6-C) the draw replaces the text box
    finishDrag(false); setCursor('');
    if (edits && edits.isAddedText && edits.isAddedText(id)) { // Phase 3.2.7-A: a new text box is edited with its own editor (its text structure is not a file's); a resized one is refused like any other shape (its text is stretched)
      const node = handle.nodes.get(id); if (!node) return { ok: false, reason: 'no-text', message: 'This text box is not drawn.' };
      if (sizes.get(id)) { const v = { ok: false, reason: 'resized', message: 'A resized text shape cannot be edited yet: its text is stretched.' }; onEdit?.({ id, phase: 'refused', reason: v.reason, message: v.message }); return v; }
      const lk = edits.addedLook ? edits.addedLook(scene, id) : null; // what typing into an empty box looks like (its default run, style record applied)
      const look = lk ? { color: lk.hex ? `#${lk.hex}` : '', family: fontStack(lk.font, lk.rtl), size: lk.sz, bold: lk.b, italic: lk.i } : null;
      const session = startFreeEdit(node, { point: pt, texts: edits.getAdded(id).paras.map((p) => p.text), look, onEnd: (why, draft) => afterEdit(id, why, draft) });
      if (!session) return { ok: false, reason: 'no-text', message: 'This text box has no text area.' };
      editing = { id, session };
      node.style.touchAction = 'auto'; node.style.cursor = 'text';
      outline?.classList.add('sf-editing');
      onEdit?.({ id, phase: 'start', locked: 0, added: true });
      return { ok: true };
    }
    const node = handle.nodes.get(id); const v = textEditability(scene.byId.get(id), { node, resized: !!sizes.get(id) });
    if (!v.ok) { onEdit?.({ id, phase: 'refused', reason: v.reason, message: v.message }); return v; }
    const e = scene.byId.get(id);
    const session = startTextEdit(node, { point: pt, onEnd: (why, draft) => afterEdit(id, why, draft), paras: (edits ? edits.effectiveText(e) : e.text).paras, orig: e.text.paras });
    if (!session) return { ok: false, reason: 'no-text', message: 'This shape has no drawn text to edit.' };
    editing = { id, session };
    node.style.touchAction = 'auto'; node.style.cursor = 'text'; // (the values are put back, in place, when the mode ends)
    outline?.classList.add('sf-editing');
    onEdit?.({ id, phase: 'start', locked: session.locked });
    return { ok: true };
  }
  /**
   * The session ended (by itself or through endEdit) and the DOM is the one it was drawn with: the controller is back to normal. `draft` = the text change to keep (Phase 3.2.5-B: every exit but Escape, a
   * structure violation and reset), handed to the edit-state, and the element's text box is drawn again from the edit-state so the slide shows what it holds. Without an edit-state nothing is kept (3.2.5-A).
   */
  function afterEdit(id, why, draft) {
    editing = null; let committed = false; let changed = false;
    let box = null; // Phase 3.2.7-A: set for a new text box: { empty } = what its record holds now
    if (edits && edits.isAddedText && edits.isAddedText(id)) {
      if (draft && draft.free) { const r = hist('Edit text', id, () => edits.setAddedText(id, draft.texts)); committed = r.ok; changed = r.ok && r.changed; }
      const rec = edits.getAdded(id); box = { empty: !rec || isBlankText(rec.paras.map((p) => p.text)) };
    } else if (draft && edits) {
      const r = hist('Edit text', id, () => edits.commitText(scene, id, draft)); committed = r.ok; changed = r.ok && r.changed;
      if (changed) handle.setText?.(id, edits.effectiveText(scene.byId.get(id)), true, edits.hasText(id)); // (a shape back at the file's text is drawn as the file has it)
    }
    const node = handle.nodes.get(id);
    if (node && selected === id) { node.style.touchAction = 'none'; node.style.cursor = 'move'; }
    outline?.classList.remove('sf-editing');
    onEdit?.({ id, phase: 'end', reason: why, committed, changed, skipped: !!(draft && draft.skipped), ...(box ? { added: true, empty: box.empty } : {}) });
  }
  /** End text edit mode (the original text is put back). */
  function endEdit(why = 'api') { if (editing) editing.session.end(why); }

  // ---- styles (Phase 3.2.6-C) ----
  /** Draw the edit-state's CURRENT style record of `id` (null: the file's own style) with the renderer. Resolves to { drawn, stale }: `stale` = a newer draw of this element began meanwhile, so the renderer drew nothing for this one. */
  function drawStyle(id) {
    const rec = edits.getStyle(id); const n = (styleSeq.get(id) || 0) + 1; styleSeq.set(id, n);
    if (!handle.setStyle) return Promise.resolve({ drawn: false, stale: false });
    if (rec) drawing++; // (a null record is drawn at once: there is nothing to wait for)
    let p; try { p = handle.setStyle(id, rec); } catch { p = false; }
    return Promise.resolve(p).catch(() => false).then((drawn) => { if (rec) drawing--; return { drawn: !!drawn, stale: styleSeq.get(id) !== n }; });
  }
  /** The committed style records of this slide that can be drawn here (an edit-state without style methods has none). */
  const styledHere = () => (edits && edits.stylesForSlide ? edits.stylesForSlide(scene.part).filter((m) => selectable(scene, handle, m.id)) : []);
  /**
   * Change the style of an element (Phase 3.2.6-C): `patch` is the edit-state's { text?, fill?, line? } (see commitStyle; `null` reverts). Resolves to { ok, reason? } as commitStyle answers, plus for a commit that changed something
   * { drawn, stale }. Extra reasons: 'no-edit-state' (the controller has no edit-state to keep it in), 'not-styleable' (also for an element that is not drawn / selectable here), 'disposed'. Nothing is changed on a refusal.
   */
  async function style(id, patch, opts) {
    if (disposed) return { ok: false, reason: 'disposed' };
    if (!edits || typeof edits.commitStyle !== 'function' || typeof edits.getStyle !== 'function') return { ok: false, reason: 'no-edit-state' };
    if (!selectable(scene, handle, id)) return { ok: false, reason: 'not-styleable' };
    const name = edits.styleLabel ? edits.styleLabel(patch) : 'Change style'; // Native N5: one step; a colour dragged in a picker (`opts.coalesce`, one commit per input event) is merged into one step per element and property
    const r = hist(name, id, () => edits.commitStyle(scene, id, patch), opts && opts.coalesce && /^Change (?!style$)/.test(name) ? { coalesce: `style:${id}:${name}` } : undefined);
    if (!r.ok) return r;
    if (!r.changed) return { ...r, drawn: false, stale: false }; // (already what the edit-state holds, so it is already what is drawn)
    endEdit('style'); // the text box is drawn again: a draft being typed is kept first
    const d = await drawStyle(id);
    return { ...r, drawn: d.drawn, stale: d.stale };
  }

  function select(id) {
    if (!selectable(scene, handle, id)) return false;
    if (id === selected) return true;
    edits?.history?.breakCoalesce(); // (Native N5: another element: a colour change does not merge across it)
    endEdit('select');
    finishDrag(false); setCursor('');
    if (selected != null) grabbable(selected, false);
    outline?.remove();
    outline = drawOutline(id); selected = id; grabbable(id, true);
    onChange?.(id);
    return true;
  }
  function clear() {
    if (selected == null) return;
    edits?.history?.breakCoalesce();
    endEdit('clear');
    finishDrag(false); setCursor('');
    grabbable(selected, false);
    outline?.remove(); outline = null; selected = null;
    onChange?.(null);
  }

  const typeOf = (e) => (e.pointerType === 'touch' || e.pointerType === 'pen' ? e.pointerType : 'mouse');
  const onDown = (e) => {
    finishDrag(false); // a new press while a drag is open (a second finger, another button) means the drag was not what the person meant
    if (editing) { // the text is being edited: a press on that element belongs to the text (caret, text selection), a press anywhere else ends the mode and is then an ordinary press
      if (editing.session.inner.contains(e.target) || handle.nodes.get(editing.id)?.contains(e.target) || pick(e.clientX, e.clientY, typeOf(e)) === selected) { down = null; return; } // (the blank part of an unfilled text box is not 'painted', but a press on it is a press on the shape)
      endEdit('outside');
    }
    if (!e.isPrimary || (e.pointerType === 'mouse' && e.button !== 0)) { down = null; return; } // a second finger or a non-primary button is not a click
    down = { id: e.pointerId, x: e.clientX, y: e.clientY, type: typeOf(e) };
    // pressed on the element that is already selected (and visually on top there): this press may become a drag
    const gr = selected ? grabAt(e.clientX, e.clientY, down.type) : null; const hd = gr && gr.hdl; // a handle of the selected element (they are transparent to input, so this is found by geometry): this press may become a resize (Native N6-A: or, on the rotation knob, a rotation)
    if (gr && gr.spin) { down.p0 = slidePt(e.clientX, e.clientY); down.grab = !!down.p0; if (down.grab) down.spin = true; }
    else if (hd) { down.p0 = slidePt(e.clientX, e.clientY); down.grab = !!down.p0; if (down.grab) down.hdl = hd; }
    else if (selected && pick(e.clientX, e.clientY, down.type) === selected) { down.p0 = slidePt(e.clientX, e.clientY); down.grab = !!down.p0; }
  };
  // a finger that starts on a handle resizes instead of scrolling the page (the handles are transparent to input and half of them lie outside the element, so touch-action cannot do this)
  const onTouchStart = (e) => { if (!editing && selected != null && e.touches.length === 1 && e.cancelable && (handleAt(e.touches[0].clientX, e.touches[0].clientY, 'touch') || knobDist(e.touches[0].clientX, e.touches[0].clientY, 'touch') != null)) e.preventDefault(); };
  const onPointerMove = (e) => {
    const d = down;
    if (!d) { if (e.pointerType !== 'touch' && selected != null && !drag && !editing) { const g = grabAt(e.clientX, e.clientY, typeOf(e)); setCursor(g && g.spin ? 'grab' : g ? cursorFor(g.hdl, rotOf(selected)) : ''); } return; } // no press: the resize cursor over a handle
    if (!d.grab || e.pointerId !== d.id) return;
    if (d.type === 'mouse' && !(e.buttons & 1)) { // the button was released where we could not see it (a dialog, another window): finish like a release instead of sticking to the pointer
      if (drag) finishDrag(true); down = null; return;
    }
    if (!drag && Math.hypot(e.clientX - d.x, e.clientY - d.y) > TAP[d.type]) beginDrag(d);
    follow(e, d);
  };
  const onUp = (e) => {
    const d = down; if (!d || e.pointerId !== d.id) return; // a stray pointerup (no press of ours in flight, or another pointer's release) is not ours: it neither drops the pending press nor orphans an open drag
    down = null;
    if (d?.grab && e.pointerId === d.id) {
      if (!drag && Math.hypot(e.clientX - d.x, e.clientY - d.y) > TAP[d.type]) beginDrag(d); // released far from the press without a move event in between: still a drag
      if (drag) { follow(e, d, true); finishDrag(true); return; } // a drag is never also a click
    }
    if (!d || e.pointerId !== d.id || Math.hypot(e.clientX - d.x, e.clientY - d.y) > TAP[d.type]) return; // moved: a drag or a text selection, not a click
    if (d.spin) return; // (Native N6-A: a tap on the rotation knob changes nothing: the knob is not part of the element it turns)
    const id = pick(d.x, d.y, d.type); // what was under the pointer when it was pressed
    if (id) {
      select(id);
      if (d.type !== 'mouse') { // a mouse double-clicks (onDblClick); a pen or a finger taps twice
        const now = e.timeStamp; const t = lastTap;
        if (t && t.id === id && now - t.t < 350 && Math.hypot(e.clientX - t.x, e.clientY - t.y) < 24) { lastTap = null; beginEdit(id, { x: e.clientX, y: e.clientY }); } else lastTap = { id, t: now, x: e.clientX, y: e.clientY };
      }
    } else { clear(); lastTap = null; }
  };
  const onDblClick = (e) => {
    if (editing || e.button !== 0) return;
    const id = pick(e.clientX, e.clientY, 'mouse'); if (id == null) return;
    if (id !== selected && !select(id)) return;
    beginEdit(id, { x: e.clientX, y: e.clientY });
  };
  const onCancel = () => { finishDrag(false); down = null; };
  const onLost = (e) => { if (drag && e.target === root && e.pointerId === drag.pid) finishDrag(false); }; // capture taken away before the pointer was released (a descendant losing implicit touch capture is not that)
  const onDragStart = (e) => { if (down?.grab || drag) e.preventDefault(); }; // the browser's own drag-and-drop of a text selection would cancel the pointer
  // moves committed earlier on this slide (a redraw, another slide and back, another tab and back) are drawn where they were left, before anything is selected
  if (edits) {
    for (const m of edits.forSlide(scene.part)) if (selectable(scene, handle, m.id)) setOffset(m.id, m.slideDelta);
    for (const m of edits.resizesForSlide(scene.part)) if (selectable(scene, handle, m.id)) setSize(m.id, m.slideFrame); // resizes committed earlier (3.2.4-B) come back the same way
    let texted = false; for (const m of edits.textsForSlide(scene.part)) if (selectable(scene, handle, m.id) && handle.setText?.(m.id, edits.effectiveText(scene.byId.get(m.id)), false, true)) texted = true; // and so do the texts (3.2.5-B)
    if (texted) handle.fitText();
    ready = Promise.all(styledHere().map((m) => drawStyle(m.id))).then(() => {}); // and the styles (3.2.6-C): last, so a styled text is drawn from the committed text
  }
  root.addEventListener('pointerdown', onDown);
  root.addEventListener('touchstart', onTouchStart, { passive: false });
  root.addEventListener('pointermove', onPointerMove);
  root.addEventListener('pointerup', onUp);
  root.addEventListener('pointercancel', onCancel);
  root.addEventListener('lostpointercapture', onLost);
  root.addEventListener('dragstart', onDragStart);
  root.addEventListener('dblclick', onDblClick);

  return {
    get id() { return selected; },
    get dragging() { return drag ? drag.id : null; },
    /** The handle ('nw' … 'w') of the resize drag in progress, or null (no drag, or a move). */
    get resizing() { return drag ? drag.hdl : null; },
    pick, select, clear,
    /** Change the style of an element and draw it (Phase 3.2.6-C, async, needs an `edits` option): see the header and style(). */
    style,
    /** Resolves when the style records of this slide, drawn on attach, are drawn (or were replaced by a newer draw). */
    get ready() { return ready; },
    /** The id of the element whose text is being edited (Phase 3.2.5-A), or null. */
    get editing() { return editing ? editing.id : null; },
    /** Start text edit mode for the selected element (see the header): { ok: true } or { ok: false, reason, message }. */
    beginEdit,
    /** End text edit mode: the original text is put back. */
    endEdit,
    /** The draft text of the element being edited, one string per paragraph (null when not editing). Never written anywhere. */
    editText() { return editing ? editing.session.text() : null; },
    /** The preview offset of an element in slide points ({ dx: 0, dy: 0 } when it has not been moved). */
    offset(id) { return { ...offsetOf(id) }; },
    /** Put every moved and resized element of this slide back at its file frame, committed moves and resizes included (the explicit undo: there is nothing to undo in the scene). */
    reset() { endEdit('reset'); finishDrag(false); hist('Reset slide edits', null, () => { if (edits) { if (edits.discardStyle && edits.stylesForSlide) for (const m of edits.stylesForSlide(scene.part)) { edits.discardStyle(m.id); drawStyle(m.id); } let t = false; for (const m of edits.textsForSlide(scene.part)) { edits.discardText(m.id); handle.setText?.(m.id, scene.byId.get(m.id).text, false); t = true; } if (t) handle.fitText(); } for (const id of [...sizes.keys()]) { setSize(id, null); edits?.discardResize(id); } for (const id of [...offsets.keys()]) { setOffset(id, ZERO); edits?.discard(id); } }); },
    /** Native N6-A: the angle the element is drawn at now, degrees clockwise (a rotation in progress counts). */
    rotation(id) { return scene.byId.get(id) ? drawnRot(id) : null; },
    /** Native N6-A: whether a rotation drag is in progress. */
    get rotating() { return drag && drag.spin ? drag.id : null; },
    /** Native N6-A: mirror the selected element about its centre ('h' left to right, 'v' top to bottom) and keep it as ONE step of the history. Returns the edit-state's { ok, edit, changed } or { ok: false, reason }; the host builds the scene again when it changed (onRotate with `flip`). */
    flip(axis, id = selected) {
      if (id == null || id !== selected) return { ok: false, reason: 'not-selected' };
      if (!edits || !edits.commitFlip) return { ok: false, reason: 'no-edit-state' };
      endEdit('api'); finishDrag(false);
      const r = hist(axis === 'v' ? 'Flip vertical' : 'Flip horizontal', id, () => edits.commitFlip(scene, id, axis));
      if (r.ok) onRotate?.({ id, rot: scene.byId.get(id)?.world?.rot || 0, phase: 'end', flip: axis, changed: !!r.changed });
      return r;
    },
    /** The size of an element as drawn, in slide points: { w, h } and { dw, dh } against the file ({ dw: 0, dh: 0 } when it has not been resized). With an `edits` option a completed resize is in the edit-state too. */
    size(id) { return sizeInfo(id); },
    /** Phase 3.2.7-F / Native N1: align the selected element (original or made in the preview) to the slide ('left' | 'hcenter' | 'right' | 'top' | 'vcenter' | 'bottom'): see alignSelected(). */
    align: alignSelected,
    /** Native N1: how many elements of this slide can be selected, aligned and snapped to (original and made in the preview): the page shows its Align panel when this is not 0. */
    get selectableCount() { return snapIds().length; },
    /** Phase 3.2.7-F: equal gaps between the elements made in the preview on this slide, 'horizontal' or 'vertical': see distributeMade(). */
    distribute: distributeMade,
    /** Phase 3.2.7-F: whether a move snaps (the host's switch; Alt held during a drag overrides it). */
    get snap() { return snapOn; },
    setSnap(on) { snapOn = !!on; if (!snapOn) guidesOff(); },
    /** The box (slide points: l, t, r, b, cx, cy, w, h) an element is drawn in now, or null. */
    box(id) { return boxAt(id); },
    dispose() {
      disposed = true; endEdit('dispose'); finishDrag(false); guidesOff(); setCursor(''); for (const id of [...rots.keys()]) setRot(id, null); for (const id of [...sizes.keys()]) setSize(id, null); for (const id of [...offsets.keys()]) setOffset(id, ZERO); // the preview goes off the drawn slide; committed moves and resizes stay in the edit-state and are drawn again by the next controller
      root.removeEventListener('pointerdown', onDown); root.removeEventListener('touchstart', onTouchStart); root.removeEventListener('pointermove', onPointerMove); root.removeEventListener('pointerup', onUp); root.removeEventListener('pointercancel', onCancel);
      root.removeEventListener('lostpointercapture', onLost); root.removeEventListener('dragstart', onDragStart); root.removeEventListener('dblclick', onDblClick);
      if (selected != null) grabbable(selected, false);
      outline?.remove(); outline = null; selected = null; down = null;
    },
  };
}
