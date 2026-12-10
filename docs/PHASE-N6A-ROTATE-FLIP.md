# Native N6-A: rotation and flip

Scope: turn and mirror (Flip horizontal / Flip vertical) shapes, pictures and connectors in the Rendered preview: the elements of the file, copies of them and the elements made in the preview alike. Preview only: nothing is written to the file and nothing is exported in this phase.

## 1. Architecture audit (what was already there)

| Finding | Consequence |
|---|---|
| `scene.js` places every element from its own `<a:xfrm>` (`rot`, `flipH`, `flipV`) through `localMatrix` and the parents' `groupMatrix`; `decompose(W)` gives the drawn `rot` and `flipX` (a vertical flip is a horizontal flip plus 180 degrees). Selection, hit-testing, the outline, resize, align and snap all read `world.rot` / `world.corners` | If the scene is built with a different own rot / flips, everything that measures or draws follows with no further change |
| The edit-state keeps records beside the scene (`moves`, `resizes`, ...); a move is a translation in slide space, a resize is in the element's own axes about its centre | Both are independent of the element's own rotation and flips: they stay exactly as they are |
| The rotation knob (`.sf-rot`) was drawn but inert (`pointer-events: none`, no record anywhere) | Interactive handling is by geometry, like the resize handles; the drawing and `pick()` are unchanged |
| `buildScene` already takes edit-state input (`added`, `deleted`) and the page rebuilds the scene when `sigOf` changes | Rotations join that path: one more input and one more part of the signature |

## 2. Design (the smallest safe one)

- **Record** (`edit-state.js`, slot `rotations`, one per element id, replaced never changed, sealed in history snapshots): `{ id, part, slideIndex, parentId, kind, posSource, origin: { rot, flipH, flipV }, rot, flipH, flipV }`: the element's OWN values after the edit (what `<a:xfrm rot flipH flipV>` would hold) and the file's values (`origin`). A result equal to the file (within 0.002 degree) removes the record.
- **Scene**: `buildScene(..., { rotations })` replaces `e.xfrm.rot / flipH / flipV` before the element is placed; the file's values stay in `e.xfrmFile`, `e.rotated` is true. The XML is untouched.
- **Maths** (`transform.js`, pure): the person works in slide space (turn to 37.5 degrees, mirror left to right); `solveRot` / `ownForRotation` / `ownForFlip` convert that into own values through any parent (rotated, flipped, scaled, nested) by solving `decompose(parent x own).rot = wanted`. Flip toggles the own flipH (or flipV) and turns `rot` to the mirror angle, like PowerPoint (rot 20 + Flip horizontal = flipH, rot 340).
- **Controller** (`selection.js`): pressing the knob (nearest of knob / handles wins) starts a rotation drag about the drawn centre, relative to where the pointer was pressed; Shift snaps the DRAWN angle to 15 degrees (also when pressed or released in the middle of the drag); Escape cancels; the release commits one history step ("Rotate"); a tap on the knob changes nothing. `flip(axis)` commits one step ("Flip horizontal" / "Flip vertical"). The controller reports `onRotate`; the page draws the slide again from the edit-state.
- **Page** (`rendered.js`): `sigOf` includes the rotations; a row of two Flip buttons of its own (`.sf-xform`), on for what can be turned.
- **Copies**: a copied element is written with the record's own values; the children of a copied group get copies of their records (new ids, mapped parents); `duplicateAdded` copies the record; deletion drops it (undo brings it back).

Can be turned / flipped: shapes, pictures and connectors of the slide (file, copies, made in the preview). Cannot: groups, alternate-content wrappers, tables, charts, master / layout shapes, deleted elements (refused with a reason, nothing changes).

## 3. Known limits

- The knob is drawn 24 points above the element and the slide clips the outline: an element within about 24 points of the slide's top edge shows no usable knob (move it down, or use the Flip buttons).
- A child of a group with an uneven scale under a turn is drawn without its skew (as before): its decomposed size depends on the angle, its centre does not; copying it stays refused ('sheared'), as in N4.
- Shift snaps the drawn angle; inside a turned group the stored own rotation is then not a multiple of 15.
- Groups themselves cannot be turned or flipped yet; no numeric angle field; no touch test in this phase (the touch start is guarded like the resize handles').
