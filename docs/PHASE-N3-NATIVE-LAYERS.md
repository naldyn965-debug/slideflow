# Native N3: Layers & Ordering for original PPTX elements

Phase 3.2.7-E gave the elements *made in the preview* a stacking order (Bring to Front, Send to Back, Bring Forward, Send Backward, a Layers list). Native N3 extends the **four buttons** to the **original elements of the PPTX**, and lets the original elements and the elements made in the preview **be ordered against each other**. Nothing else is in scope: no duplicate of original elements, no multi-selection, no distribute, no undo / redo, no export, no refactoring, no redesign.

## What the person sees
- Select any element of the slide (a shape, picture, line, text box, a child of a group, a chart / SmartArt / OLE box) and use **Bring to front / Bring forward / Send backward / Send to back** in the Layers panel. The slide is drawn again in the new order, the element stays selected, and the status line says what happened: *Brought “f-green” forward (preview only: not saved).*
- A step passes the **nearest element that can be seen** above (or below) it. Deleted elements (Native N2), hidden elements, the undrawn branch of alternate content and elements with no position are **not a step** (passing them would change nothing visible). *Front* / *back* go to the very top / bottom of the element's level.
- A button is **off** when it could change nothing (the element is already the top / bottom one that can be seen on its level). A forced click says *“…” is already in front of the others* (*… in its group* for a group child).
- **Groups.** A group is one unit among its siblings: an element passes a group with all its children, and a child of a group only changes places with the other children of **its own group** (a child can never leave its group, never cross into another). *Bring to front* for a child means the top of its group. A group nested in a group follows the same rule at every depth.
- **Original and added elements share the slide's own level.** An element made in the preview can now be sent *behind* an element of the file, and an element of the file can be brought *in front of* one made in the preview. (Before N3 added elements always stayed above the file's elements.) New and duplicated elements still go on top of everything.
- The **Layers panel** is shown whenever the slide has an element that can be selected (before: only when something was added); the list still shows the elements made in the preview only, top first (*none added* when it is empty). Dragging a row and Alt+Up / Alt+Down on a row work as before (a drop still means a place among the added elements; Alt+arrows are the button steps).
- **Alternate content** (`mc:AlternateContent`): the wrapper is one unit and can be passed or moved, but nothing *inside* it (either branch, at any depth) can be reordered: all four buttons are off, and a forced click says *… is inside alternate content, so its order cannot be changed here*.
- The order is **temporary**: it lives in the open preview, closing the dialog forgets it, the uploaded file is never changed.

## How it works (small on purpose)
| Piece | Change |
|---|---|
| `js/model/native-layers.js` (new, read-only, imports nothing) | `siblingsOf(scene, parentId)` (one level of the tree, checked for consistency), `resolveOrder(saved, base)`, `participates(scene, id, gone)`, `planMove(scene, id, to, ctx)` (what one step would do, or a refusal reason), `arrangeInfo(scene, id, ctx)` (what the buttons may offer), `stackZ(scene, savedOf)` (the whole slide's order as a z value per element). Reads the scene; writes nothing. |
| `js/model/edit-state.js` | A sixth record map, `stacks`: one record per **reordered level** (the slide's own level or one group): `{ key, part, slideIndex, parentId, orig, order }` (`orig` = the file's order of that level, `order` = the complete new order, lowest first). New: `reorderElement(scene, id, to)`, `layerInfo(scene, id)`, `layerZ(scene)`, `stacksFor(part)`, `listStacks()`, `hasStack(part, parentId)`. A record equal to the file's order is not kept; `removeAdded` takes the element out of its record; `clear()` forgets the orders. `reorderAdded` (the list's own call) keeps working and now also keeps the slide's record consistent. The added records' own order (`addedFor`, `layerOrder`) always equals the added elements' order relative to each other, so the panel and the scene need nothing new. |
| `js/render/render.js` | `renderSlide(scene, host, { z })`: `z` is a Map element id → z (from `layerZ`); the elements are drawn in that order (the DOM order **is** the paint order, no `z-index` anywhere) and `data-z` carries it. Without it, or for an element it does not name, nothing changes. |
| `js/render/selection.js` | The hit test compares the z the elements are **drawn** with (`data-z`) instead of the scene's own `z` (two lines; matters for the hairline reach of thin lines). |
| `js/ui/rendered.js` | `draw()` passes `edits.layerZ(scene)`; `reorderLayer(id, to)` calls `edits.reorderElement` for the four words (any element) and keeps `reorderAdded` for a drop on the list; `syncLayers` tells the panel what the buttons may do (`layerInfo`) and whether to show. |
| `js/ui/layers.js` | `sync({ items, selected, arrange })`: `arrange` = `{ show, forward, backward }` decides the buttons and the visibility; without it the panel behaves as in 3.2.7-E. Texts updated (no longer *"you added"*). |
| `js/model/scene.js` | **Not changed.** The Scene Model keeps the file's order and the z it was built with; a scene built again from the file after any number of reorders is identical (checked by the tests). |

**Reused, not re-invented:** the edit-state (one more record map), the scene-rebuild road of 3.2.7-E (the slide is drawn again from the edit-state), the status line and refusal messages, the deleted-element flags of N2, the same tree facts as N2 (`childIds`, `parentId`, wrappers, `rendered`, `world`).

### Why a record per level
Z order in PowerPoint is the order of the *children of a node*. Recording the complete list of the level that was reordered keeps a group a block, makes "a child never leaves its group" structural (a level's list can only be a permutation of that level's own children), keeps ids that are deleted or hidden in the list (a later export reads the full order), and makes unknown ids harmless (a new element goes on top, a removed one is ignored).

## Refusals (a reason, and nothing changes)
`no-slide`, `unknown`, `not-slide` (a master / layout shape: they stay behind the slide), `deleted`, `hidden`, `not-drawn` (the undrawn branch of alternate content, a group with nothing drawn in it), `unplaced` (no position), `unsupported` (inside alternate content), `bad-position` (not one of the four words), `unsafe-structure` (the scene's tree is inconsistent: a child list that does not match the parents, a cycle), `stale-scene` (the scene was built before the added elements changed; it must be built again). A step with nothing to pass is **not** a refusal: `ok: true, changed: false`, and the version does not move.

## The PPTX and the Scene Model are never touched
The tests take the SHA-256 of every part of the package and the serialised slide, layout and master XML before and after all the operations, and compare the scene objects built before (ids, z, parents, children, flags, frames, world matrices) and a scene built again afterwards: all identical. `native-layers.js` contains no DOM / XML / storage / network call and assigns to no property of the scene (static guard); `scene.js` knows nothing of ordering (static guard).

## Existing tests changed (only the assertions that stated the old restriction)
- `layers.mjs` (3.2.7-E): the real-UI checks measure the order of the added elements **among themselves**, which N3 no longer keeps above the file's elements. They now run on **BARE**, a temporary copy of `p321-selection.pptx` with no shapes on its slides (the same device `align.mjs` uses for N1); every assertion about the added elements is unchanged. The three checks that stated the restriction (*a file element is selected: the four buttons are off; a forced click reorders nothing and touches no file element*) are replaced by one setup check; their inverted counterparts are in `native-layers.mjs` (a file element selected: the buttons are on and work). Two static guards were updated for the new code (`added.clear()` now occurs in `orderAdded` too; the comment the redraw guard looks for). 11 checks of the panel control on its own (with and without the new `arrange` input) were added so the 3.2.7-E rules of the control stay covered. Count 136 → 145.
- `elements.mjs`, `selection.mjs`: the import-list guards of `edit-state.js` include `./native-layers.js`.
No other test file was changed.

## Limits
- **Preview only.** Nothing is written to the PPTX; there is no export, no undo / redo, no persistence across closing the dialog.
- **Inside alternate content nothing can be reordered** (the other branch is a twin of the one drawn; reordering one without the other would let a viewer that picks the other branch show a different order). The wrapper itself can move.
- **No overlap logic.** A step passes the next element that can be seen on the level whether or not it overlaps it, as 3.2.7-E did for added elements (it never looked at geometry). With many elements a step may therefore change nothing the person can see; how PowerPoint itself treats non-overlapping neighbours was not checked here.
- **Hidden elements cannot be selected, so they cannot be targeted**; the model refuses them (`hidden`). They keep their place in the list and are never a step.
- **A group's own `hidden` flag** only hides the (empty) group box in the renderer, not its children (existing limitation, unchanged); a group takes part in ordering when any child is drawn and visible.
- **Master and layout shapes** are never reordered and always stay behind the slide.
- **Groups are not selectable** (unchanged); since Manual Layers (`docs/PHASE-MANUAL-LAYERS.md`) the panel can choose a group row and drag it as a unit, and the model supports it (`reorderElement` on a group moves it with its children) and the tests cover it.
- **Records keep deleted ids** by design; a later export has to read `stacksFor` together with `deletedFor`.
- **Not tried** on a real phone, in Safari / Firefox, or with PowerPoint (nothing is exported).

## Tests
`node tests/native-layers.mjs` (283 checks since Manual Layers, fixture `tests/fixtures/n3-layers.pptx` from `python3 tests/make_fixture_n3.py`) and `node tests/mutations-N3.mjs` (101 mutations; nine documented as equivalent, the rest killed with the static guards off). Details, results of the existing suites and what is not covered: `TESTING.md`, section "Native N3".
