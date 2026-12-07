# Native N4: duplicating ORIGINAL PPTX elements

Scope: Duplicate (button and Ctrl/Cmd+D) now also copies the elements of the PPTX file itself: shapes, text boxes, pictures, freeforms with a picture fill, connectors and groups, wrapped pictures included. Preview only: the file, the parsed documents and the Scene Model are never written. Not in scope (not started): N5, Undo/Redo, export, UI redesign.

## 1. Audit of the existing duplication (before N4)
- Elements made in the preview are **records** in the edit-state (`added`): a text box, shape or icon is a few fields (`kind`, frame, `paras` / `vb`). `textbox.js` turns each record into a **detached XML element** every time the slide's scene is built, so the scene walks it like a file element.
- `duplicateAdded` copied such a record: new id (above every id of the slide), name, the frame the original has NOW + an offset of 4% of the shorter side (the other way when it would leave the slide), plus its text / style records. It refused everything that was not a record (`not-added`). The page enabled Duplicate only for `isAdded` elements.
- Consequences for the file's elements: there is no record to copy; pictures and groups have no record kind; a picture's `r:embed` and a hyperlink's `r:id` are relationship ids of the slide, which a record cannot carry; shape ids and connector ends are inside the XML.

## 2. Design
- A copy of a file element is **one more record kind**, `clone`: `{ id, part, xmlId, kind: 'clone', name, xml, ids, rels, from }`. `xml` is the serialised copy of the element subtree, `ids` every new shape id, `rels` the relationships the copy uses.
- `js/model/native-duplicate.js`: `planDuplicate` (what is copied, or the refusal reason; reads only), `buildClone` (works on a `cloneNode` of the element: fresh shape ids in document order, connector ends mapped, `a16:creationId` removed, fresh relationship ids, the new frame written, serialised and parsed back to be sure it is valid XML), `usedShapeIds`, `dupReasonText`.
- `textbox.js` parses a `clone` record into a fresh detached element on every scene build (`cloneElement`); `scene.js` builds the slide's relationships as a **copy** of the file's plus the records' (the cached file relationships are never written).
- `edit-state.duplicateNative` commits nothing until the copy exists and is valid (a failure is `clone-failed`, nothing changed), then adds the record and copies the preview edits with new ids. `duplicateElement` picks the old path (`duplicateAdded`, unchanged) for preview elements and the native path for the rest; a copy of a copy is a native duplication of the record's own element.
- Because the copy is an ordinary element of the slide's level it takes part in selection, the Layers panel and arrange buttons, drag, resize, style and text edit, align, delete (`removeAdded`), and rendering with no special case. Removing a copy also removes everything kept for the shapes inside it. Deleting the last shape inside a copy removes the copy (`removedCopy`).

## 3. What is copied
- **The unit**: the element; when it is the only child of a group (design tools wrap every picture), that wrapper group (the N3 `arrangeUnit` rule); a group chosen on the Layers panel as a whole. A unit at the slide's level keeps its own `<a:xfrm>` (rotation, flips, child space) and only gets a new position. A unit inside another group is copied out to the slide's level with the frame it is drawn with (world frame; a flip is folded into one flip + rotation, the drawing is identical).
- **Frame**: the frame the original has NOW (committed move and resize) + 4% of the shorter slide side down and right, up and left when its rotated bounds would leave the slide.
- **With new ids**: committed text and style edits of every copied shape, moves / resizes of the children of a copied group, the order of the children inside a copied group. Deleted shapes are left out. Hidden shapes keep `hidden`.
- **Relationships**: one fresh relationship id per relationship the copy uses (picture, picture fill, hyperlink, slide jump), the same part / target behind it. Two uses of one relationship inside a copy share one new relationship. Nothing is shared by id with the original, so deleting the original leaves the copy intact (and the original's relationship is no longer reported as shared with the copy).
- **Connectors**: an end attached to a shape inside the copy follows the copy; an end attached to a shape outside it is dropped (the copy must never attach to the original's shape). The status line says how many were dropped.

## 4. Refused (a reason in the status line, nothing changes)
`no-slide`, `unknown` (also: a stale scene), `not-slide` (layout / master shape), `deleted`, `hidden`, `not-drawn`, `unplaced`, `alternate-content` (the unit is, holds or is inside `mc:AlternateContent`), `unsupported-kind` (table, chart, SmartArt, embedded object, content part, unrecognised element), `no-transform` (group with no position), `sheared` (a unit inside a group that is scaled unevenly and rotated), `group-fill` (a unit inside a group that takes its fill from it), `missing-rel`, `unsupported-rel` (video / audio / custom data / any relationship that is not an image, hyperlink or slide link), `too-large` (> 1000 shapes), `unsafe-structure`, `clone-failed`.

## 5. Known limits (not covered, not claimed)
- The copy goes on top of the slide's stack, like a copy of a preview element (not directly above the original); it can then be reordered.
- A placeholder keeps its `<p:ph>` (its inherited look is preserved; a frame of its own is written). How PowerPoint treats two placeholders of the same type on export is untested: there is no export yet.
- Animations, notes and comments of the original are not copied. Elements inside alternate content are not copied.
- Rendering is checked by DOM markup and bounding boxes against the original, not pixel by pixel.
- A copy of a copy needs the scene that has the first copy (the page redraws after every duplicate; a stale scene gets `unknown`).
