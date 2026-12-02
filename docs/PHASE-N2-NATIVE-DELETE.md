# Native N2: Delete original PPTX elements

Phase 3.2.7-D gave the elements *made in the preview* Remove (and Duplicate). Native N2 extends **Remove / Delete** to the **original elements of the PPTX**. Nothing else is in scope: no duplicate of original elements, no layers or ordering of them, no undo / redo, no export, no refactoring.

## What the person sees
- Select any element of the slide (a shape, picture, line, table, text box, a child of a group, a chart / SmartArt / OLE box) and press **Delete** or **Backspace**, or tap **Remove**. The element disappears from the slide, nothing is selected, and the status line says so: *Removed “box-a” from the preview (the file is not changed; nothing is saved).*
- **Remove is on for any selected element** (it used to be on for elements made in the preview only). **Duplicate stays off for original elements**, as before.
- The deletion is **temporary**: it lives in the open preview. Closing the dialog forgets it; opening the template again shows every element. The uploaded file is never changed.
- **Groups.** A group cannot be selected (its children are), so a group is never deleted directly by the person. When the **last drawn child** of a group is deleted the group is empty and goes too, as in PowerPoint; the status line adds *The 1 group it left empty was removed too.* A group that still has a child stays as it is.
- **Connectors.** A connector that was attached to a deleted shape **stays drawn where it is**; the status line adds *2 connectors that were attached to it stay in place, no longer attached.* (A connector attached at both ends to deleted shapes is counted once.)
- The line under the slide counts the elements still drawn and adds *1 element of the file is deleted in the preview (the file is not changed).*
- Elements added in the preview keep their behaviour and message exactly (*Removed “Rectangle 1”.*).

## How it works (small on purpose)
| Piece | Change |
|---|---|
| `js/model/edit-state.js` | A fifth record map, `deleted` (id → `{ id, part, slideIndex, xmlId, tag, kind, name, parentId, role, cause }`), with `deleteNative(scene, id)`, `isDeleted`, `getDeleted`, `deletedFor(part)`, `listDeleted`, `deletionReport(scene)`. `has`, `size`, `clear` know it. The four commits (move, resize, text, style) refuse a deleted element (`reason: 'deleted'`). `removeAdded` is unchanged. |
| `js/model/native-delete.js` (new, read-only) | `planDelete(scene, id, gone)`: what one deletion covers. `referenceReport(scene, goneIds)`: what the file still says about the deleted elements. Reads the scene and its XML; writes nothing. |
| `js/model/scene.js` | `buildScene(parsed, i, { added, deleted })`: deleted elements **stay in the scene** (`byId`, `elements`, `all`) and are only flagged `deleted: true`. `sceneStats` skips them. |
| `js/render/render.js`, `fonts.js` | The renderer does not draw a flagged element; the support report (counts, kinds, issues, unplaced list, total) and the font list skip it. |
| `js/render/selection.js` | `selectable()` also checks the flag. Because a deleted element has no node, hit-testing, selection, snapping and aligning already ignore it. |
| `js/ui/rendered.js` | `removeSelected()` handles both kinds; Remove is on for any selection; the key path uses the same function; the scene signature now includes the deleted ids so a scene is rebuilt after a deletion. |

**Reused, not re-invented:** the edit-state (one more record map next to moves / resizes / texts / styles / added), `removeAdded`'s rule "drop every record kept for the element", the scene-rebuild signature of 3.2.7-A, the pending status note, `draw()`.

## What a deletion covers
`planDelete` returns the element (`target`), everything inside it (`descendant`: group children through any depth, every branch of an `mc:AlternateContent`) and every container it leaves empty (`emptied`, followed upwards through nested groups). Each gets a record; `cause` is the id the person deleted.

Refused with a reason and **nothing changed**: an unknown id, a master / layout shape (`not-slide`: template parts, not slide content), an element deleted already, the undrawn branch of alternate content (`not-drawn`: it goes with its wrapper), an element with no position (`unplaced`: not drawn, not selectable), an element made in the preview (`added`: use `removeAdded`).

A group or an alternate-content wrapper *can* be deleted as a whole through the model (all that is inside goes); the page cannot select one, so this is for the later phases that will list layers.

## No orphans
- **Edit-state records.** Deleting drops the move, resize, text and style record of every element it covers, and no commit is accepted for it afterwards, so no record can point at a deleted element.
- **Groups and alternate content.** An emptied group or wrapper is deleted with its last child, and a deleted wrapper takes every branch with it (no half-deleted `Choice` / `Fallback`).
- **Ids.** A deleted element stays in the scene, so its xml id stays taken: an element added later never reuses the id a connector or an animation of the file may still name.
- **What the file still says.** `deletionReport(scene)` lists, computed from the XML each time (so never stale, and shrinking when a connector or picture is deleted too):
  - `connectors`: kept connectors whose `a:stCxn` / `a:endCxn` name a deleted shape (end, connection site, target),
  - `animations`: `p:spTgt`, `p:bldP`, `p:bldGraphic`, `p:bldOleChart`, `p:bldDgm` that name a deleted shape,
  - `rels`: relationship ids (`r:embed`, `r:link`, `r:id`, `r:dm` ...) used by deleted elements with their kind, target, external flag, owners, whether the file has such a relationship (`missing`), and `shared` (a kept element uses it too: it must stay).
  A connector / animation entry is `shared` when another **kept** element has the same shape id (duplicate ids, the twin in the other branch of alternate content): the id alone does not name the deleted element.

This is the information a later export needs to patch the file safely (drop `stCxn` / `endCxn`, drop animation nodes, drop unused relationships and their parts). **Nothing is exported in N2**, and the report is not acted on anywhere.

## Unsupported element types
Elements the renderer draws as labelled boxes (chart, SmartArt, OLE object, a picture with a broken relationship, a table) are real elements: they can be selected and deleted, and their relationship ids appear in the report. Elements with no position (a content part, an unknown element, a placeholder without a frame) are not drawn and cannot be selected; the model refuses them (`unplaced`). Master and layout shapes are never deleted.

## The PPTX is never touched
The new code writes no DOM / XML at all (a static guard in the tests lists every writing method). The tests hash every part of the zip (SHA-256) and serialise the parsed slide, layout and master documents before and after all the deletions: identical.

## Existing tests changed (only the assertions that stated the old restriction)
- `tests/duplicate-delete.mjs`: "a file element is selected, Duplicate and Remove are off" became "Duplicate is off, Remove is on"; "Delete on a file element removes nothing" became "removes it (nothing selected, status line)"; the later "the file's own elements are drawn as at the start" ignore the one element removed; the static check of the key path matches the new code.
- `tests/elements.mjs`, `tests/align.mjs`, `tests/selection.mjs`: the "Remove stays off for an original element" checks were inverted; the import-list guards of `edit-state.js` now include `./native-delete.js`.
- `tests/mutations-3.2.7D.mjs`: `key-del-file` now mutates the new key path ("Delete does nothing on a file element").
- No test was weakened or removed otherwise; `tests/render.mjs` picks up the new fixture automatically (+2 checks).

## Limits
- **No undo / redo.** A deletion cannot be taken back in the preview except by closing and reopening the dialog. Because a deletion drops the element's move / resize / text / style records (as `removeAdded` does), a later undo will have to snapshot them.
- **Reset does not bring elements back.** The controller's `reset()` (moves and resizes of the slide) is unchanged and does not touch deletions.
- **The page cannot select a group**, so it cannot delete one; the model can.
- A kept group's own frame (`off/ext/chOff/chExt`) is not recomputed when some children are deleted (PowerPoint does); both are valid, and it is a decision for the exporter.
- Deleting a placeholder shape removes it from the slide; PowerPoint's "first Delete clears the text, second removes the placeholder" is not imitated (the preview never draws empty placeholder prompts).
- Layers, ordering, duplicate and alignment of the deleted element's neighbours are unchanged; the Layers panel lists only elements made in the preview, so nothing there changes.
- Not tried on a real phone, in Safari / Firefox, or with PowerPoint (nothing is exported).
