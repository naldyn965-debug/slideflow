# Manual Layers (after Native N3)

The Layers panel of the **Rendered** tab lists **every element of the slide that is still there** (the file's own elements and the ones made in the preview, groups with what is inside them) and reorders them by **drag and drop**, in both directions. Scope: Manual Layers only. No N4, no undo / redo, no PPTX export.

## What changed for the user
- **The list is the whole slide**, topmost first. A group is a row followed by its children, indented one step per level. An alternate-content wrapper is ONE row (what is inside it cannot be reordered, and its two branches are twins). Deleted elements are not listed; master / layout shapes are not slide content and are not listed.
- **Drag the dotted handle** of a row. A line shows where it will land (the dragged row is dimmed); releasing drops it and the slide is drawn again at once in the new order. The row stays selected.
- **A row only drops among its siblings** (the slide's own level, or its group). While dragging, the rows that are no place for it are dimmed and the list shows "not allowed"; releasing there drops nothing. A group stands for its whole block: dragging a root element over a group's children puts it at the group's edge, never inside. A group is dragged as one unit.
- **Rows that cannot be dragged** (hidden, not drawn, no position) are listed dimmed, with their reason, and their handle is off. A hidden row is still a place to drop next to (the drop is relative to the row that is shown).
- **A long list scrolls** while a drag is held near its top or bottom edge. Escape cancels a drag (and does not close the dialog).
- **Selection is synchronised both ways.** A click on a row selects that element on the slide; a click on an element of the slide marks its row and scrolls it into view. An element inside alternate content has no row of its own: its wrapper's row is marked (its order cannot be changed, so the four buttons stay off). A **group cannot be selected on the slide** (unchanged), so choosing a group row makes it the panel's own pick: the slide's selection is cleared, the row is marked, and the four buttons act on the group as one unit. Selecting anything on the slide replaces the pick.
- **The four buttons and Alt+Up / Alt+Down are unchanged** (Bring to front, Bring forward, Send backward, Send to back), and they follow the dropped element.

## Architecture (read-only scene, everything in the edit-state)
| Piece | Change |
|---|---|
| `js/model/native-layers.js` (pure, imports nothing) | `layerTree(scene, ctx)`: the rows of the panel (id, parentId, depth, kind, name, container, added, hidden, `movable`, `why`). `planDrop(scene, id, target, side, ctx)`: what dropping above / below a sibling would do. It calls `planMove` for every check of the element itself, so the refusals of the buttons and of a drop are the same. |
| `js/model/edit-state.js` | `placeElement(scene, id, target, side)`: writes the **same one stack record per level** as `reorderElement` (and the order of the added records when they pass each other). `layerTree(scene)` hands the scene and the records to the pure function. `reorderElement` and every record format are untouched. |
| `js/ui/layers.js` | Rows with `data-depth` / `data-movable` / `data-container`; sibling blocks, drop slots, the line (`data-drop`), the dimming (`data-no-drop`, list `data-drop-ok`), edge scrolling. The drop is reported as `onMove(id, { target, side })`. |
| `js/ui/rendered.js` | `syncLayers` builds the rows from `edits.layerTree`; `selectLayer` accepts any row (and keeps a group as `layerPick`); `reorderLayer` takes the new `{ target, side }` next to the four words and the old index. The wiring `onMove: (id, to) => reorderLayer(id, to)` is the same line. |
| `css/styles.css` | Indent per level (the same from level 5 on), dimmed / "cannot drag" / "no place for it" rules. |

IDs, scene, parsed documents and the PPTX are never written (the tests take the SHA-256 of every part and the serialised XML before and after). A drop writes the stack record and nothing else (no move, resize, text, style, add or delete record).

## Refusals (a reason, and nothing changes)
Everything `planMove` refuses for the element (`no-slide`, `unknown`, `not-slide`, `deleted`, `unsupported`, `not-drawn`, `unplaced`, `hidden`, `unsafe-structure`, `stale-scene`) plus the drop's own: `bad-side`, `self`, `unknown-target`, `other-level` (the target is not a sibling), `target-deleted`. A drop on the page that fails because the list changed under a drag (an element deleted meanwhile) cancels the drag and moves nothing.

## Design decisions to know
- A drop is **relative to a row** (above / below a sibling), not an index, so rows that are not shown (deleted elements, the inside of alternate content) cannot make a drop land in the wrong place.
- The status line after a drop keeps the 3.2.7-E wording ("Moved “x” to layer n of N from the top"); N counts the whole level, including hidden and deleted elements.
- Deleting the only child of a group deletes the group too (scene rule, unchanged), so it also leaves the list.

## Existing tests changed
- `native-layers.mjs`: five assertions that stated "the list shows only the elements made in the preview" now state the new list (the file's eight elements, then with the added element on top), the `panel()` helper also reports the marked row, the static guard follows the renamed variable (`edits.layerInfo(scene, cur)`), and three panel-level checks of the empty list were added (they keep `ly-show` / `ly-count` of the mutation list killed). 280 -> 283 checks.
- `layers.mjs`: two checks added (a drop on the upper / lower part of the dragged row's own place changes nothing). 145 -> 147.
- `mutations-N3.mjs`: 8 entries re-anchored (the lines they target now exist twice, in `reorderElement` and `placeElement`, or were reworded). `mutations-3.2.7E.mjs`: 8 entries re-targeted at the new drag code, `p-select-guard` removed (its premise, "the list holds added elements only", is no longer true; `mutations-ML.mjs` covers the new guard). `mutations-3.2.7F.mjs`: `r-clear` re-targeted.
- Already stale in the untouched N3 (not changed here): `p-sync-change`, `p-clear-slide`, `p-off-drawing` (3.2.7E), `btn-enable` (3.2.7D).

## Limits
- **Preview only.** Nothing is written to the PPTX; no export, no undo / redo, no persistence across closing the dialog.
- **Inside alternate content nothing can be reordered** and its children have no rows.
- **Groups are chosen on the panel only** (the slide cannot select them); the choice is forgotten when another element is selected, another slide is drawn, or the group is gone.
- **No overlap logic** (as in N3): a step passes the next drawn element on the level whether or not it overlaps it.
- **Touch** is tested with synthetic touch events (Chromium DevTools protocol), not on a real phone. **Not tried** in Safari / Firefox, or with PowerPoint (nothing is exported).
- The edge scroll steps every 30 ms while the pointer is held in the edge zone (28 px); a pointer that stays still outside the list does not scroll it.

## Tests
`node tests/manual-layers.mjs` (171 checks; fixture `tests/fixtures/n3-layers.pptx`): static guards; `layerTree` / `planDrop` / `placeElement` on the real scenes (every drop, every refusal, flat slide, groups in groups, alternate content, deleted elements, added elements and their records, a randomised run of 160 drops against an independent reference, nothing else touched); the real UI with the real mouse (drags in both directions, drop lines, Escape, hidden rows, selection both ways, the four buttons, groups as units, invalid and stale drops, a long list with edge scrolling, other slides); a phone with touch events; page health (no console / CSP errors).
`node tests/mutations-ML.mjs` (74 mutations of the new code; four documented as equivalent). Run it with `--check` to verify every mutation applies exactly once.

## Touch dragging from the handle (iOS Safari)
The drag is Pointer Events with capture and `touch-action: none` on the grip. That CSS was the only thing keeping the browser from claiming a finger for scrolling, and the grip sits in two scrollers (the list and the dialog). With `touch-action` not applied there, the browser sends `pointercancel` after the first move and the drag never starts (reproduced in Chromium by neutralising the property; not reproduced on iOS, no device was available). `js/ui/layers.js` therefore also cancels a non-passive `touchstart` on a movable grip and a non-passive `touchmove` while a drag is active, registered once on the list, as `selection.js` does for its handles. A name, or a grip that is off, still scrolls with a finger. Nothing else changed: the ordering, the group rule and the mouse drag are the same. Test: `node tests/layers-touch.mjs`.
