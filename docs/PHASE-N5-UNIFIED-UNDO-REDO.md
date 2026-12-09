# Native N5: unified Undo / Redo

Scope: Undo and Redo (buttons, Ctrl/Cmd+Z, Ctrl/Cmd+Shift+Z, Ctrl+Y) for every change made in the Rendered preview, for the elements of the PPTX file and the elements made in the preview alike: add, duplicate, delete, move, resize, text and style edits, alignment and distribution, arranging (the four ordering actions) and Layers drag and drop. Preview only: Undo / Redo restore the edit-state's own records and nothing else; the PPTX file, the parsed documents and the Scene Model are never written. Not in scope (not started): export, UI redesign, any other new feature.

## 1. Audit of the architecture (before N5)

Everything the preview changes is in the edit-state (`js/model/edit-state.js`), one per opened deck, in seven maps of plain records: `moves`, `resizes`, `texts`, `styles` (edits of any element by id), `added` (elements made in the preview and copies of file elements: records with their own XML), `deleted` (ids of file elements that are gone) and `stacks` (stacking order of the levels that were rearranged). The scene is built from the file plus `added` / `deleted` and is never mutated; moves, resizes, texts, styles and stacks are applied when a slide is drawn. Every operation of the page ends in one of 20 edit-state methods (`commit`, `commitResize`, `commitText`, `commitStyle`, `discardText`, `discardStyle`, `discardResize`, `discard`, `addElement`, `addTextBox`, `addIcon`, `duplicateAdded`, `duplicateElement`, `duplicateNative`, `reorderAdded`, `reorderElement`, `placeElement`, `setAddedText`, `removeAdded`, `deleteNative`). A change that needs a slide to be built again is detected by the page through a signature of `added` + `deleted`; the controller is attached again from the records after every draw.

What I found that matters for history:

| Finding | Consequence |
|---|---|
| All state is records in seven maps; the file / scene are separate and read-only | A snapshot of the seven maps is the whole preview state. Restoring it cannot touch the file. |
| Records are replaced, never changed, except `setAddedText`, which assigned `r.paras` in place | `setAddedText` now replaces the record (`added.set(id, { ...r, paras })`; the Map keeps its place in the order). With that, records are immutable and snapshots can share them. |
| One gesture can commit several records: Align / Distribute (`applyOffsets`, with a put-back on failure), duplicate of a group (clone + moves + texts + styles + stacks), delete of an element that empties a wrapper group, text edit commit | These must be ONE step. Handled by nested runs and by comparing snapshots by content. |
| A colour box fires `input` for every colour on the way (dragging in the native picker) | Without merging, one drag would be dozens of steps. Merged per element and property inside a one-second window. |
| The slide is always redrawn from the records after Duplicate / Delete / Reorder (`draw`) | Undo / Redo use the same road: restore, then draw again. The controller's live `offsets` / `sizes` are rebuilt from the records, never reused. |
| The Layers, Align and style panels stop key events from reaching the page | The history keys are heard in the capture phase. |
| A new empty text box that is left again is removed after the press (`afterBox`) | The add and that removal cancel (`annul`), so an abandoned empty box leaves no step. |
| Static guards in five suites pin `edit-state.js`'s import list, the add row's buttons and the count of document key listeners | Updated on purpose (see 6). |

### Operations that cannot (or should not) be history steps

| What | Why | What happens instead |
|---|---|---|
| `clear()` (the preview is closing) | It discards the deck's edits; there is nothing to go back to | Empties the content and the history; it is the only change that is not a step |
| A drag / resize in progress and the Alt / snap preview | Not an edit-state change: only the committed gesture is | One step when the pointer is released; a cancelled gesture leaves nothing |
| Typing inside a text edit session | The editor is the browser's own editable element | Ctrl+Z there is the browser's text undo; ending the edit is one step ("Edit text"); the Undo button ends the edit first and takes that step back |
| Text typed in a text field (size, font, icon search) | Same | Browser undo while the field holds uncommitted typing (`data-dirty`); the size / font box gives Ctrl+Z to the history once its value is committed |
| The controller's `reset()` | Not reachable from the page (no control calls it) | Still one step ("Reset slide edits") if used through the API |
| View state: zoom, tab, which slide is shown, the selection itself | Not content | The slide and the selection of a step are kept as step metadata and restored on Undo / Redo |
| The file, the parsed documents, the scene | Read-only by design | Never part of a snapshot, never written |

No operation of the page was found that could not take part (every one ends in the 20 methods above). The two items that are not steps by design are the closing of the deck and the preview-only gestures.

## 2. Design

**One mechanism, not one inverse per operation.** `js/model/history.js` is a pure engine: it asks its host for `capture()` (an immutable snapshot), `restore(snapshot)` and `same(a, b)`. An entry holds the snapshot from before and from after ONE logical action; Undo restores `before`, Redo restores `after`. Nothing is rebuilt from steps, so an Undo can never leave a half-reverted state: ids, records, relationships and the order of every list come back exactly as they were.

- **Snapshots** (`edit-state.js`): one `Map` per slot, holding the same records. Every record is frozen (deeply, once) when a snapshot first holds it, so a write to a kept record throws instead of silently changing an old step. An entry costs a few pointers per record.
- **Equality by content**: `same` compares the maps in order, by record identity first and by JSON content when the objects differ. An all-or-nothing batch that put everything back (a failed align, a record removed and made again) is therefore no step.
- **One logical action = one entry.** `history.run(label, fn, { meta, coalesce, annul })` takes a snapshot, runs `fn`, takes another and keeps one entry when the content differs. A run inside a run is part of the outer one. All 20 content-changing methods are wrapped when the edit-state is made (`TRACKED`), so a direct call is one step and a call inside a gesture is part of it; a refused call or a no-op leaves no step. The page opens runs of its own around gestures (duplicate, delete, add, arrange, Layers drop) and the controller around move, resize, text, style, align, distribute and reset, to give the step a name and the selection.
- **Restore** refills the seven maps in the snapshot's order and moves `version` forward (never back), so the page's scene signature and every consumer treat it as a change.
- **Merging** (`coalesce`): a run with the same key (`style:<id>:<property>`) within 1000 ms of the entry on top, with nothing undone / redone / recorded in between and starting from where that entry ended, is merged into it. A merged step that ends where it began is dropped. The key includes the element and the property (a fill drag then a text-colour drag are two steps), and a selection change ends a merge.
- **Annulment** (`annul`): the automatic removal of an empty new text box removes the add from the history instead of adding a second step; the redo list, which referred to the box, goes with it.
- **Boundaries**: at most 100 steps (`HISTORY_LIMIT`); the oldest fall off the far end and are counted (`dropped`). Undo at the start, Redo at the end and Undo / Redo while an action is open are refused with a reason and change nothing. A new action clears the redo list. Closing the preview clears everything.

**The page** (`js/ui/rendered.js`): Undo and Redo buttons in the add row (off until there is something to do; the title names the step: "Undo: Move (Ctrl+Z, or Cmd+Z on a Mac)"); `stepHistory(dir)` keeps a text edit in progress as its own step, restores, shows the slide of the step (it may be another slide), draws it again from the restored records and selects what was selected before / after the step when it still can be (an element, or a group chosen on the Layers panel). The status line says what was undone. Everything happens in the preview; the status says it is not saved.

**Keys.** Ctrl/Cmd+Z undo; Ctrl/Cmd+Shift+Z redo; Ctrl+Y redo (not Cmd+Y: on a Mac that is the browser's History). The letter is what the key types; only a layout without Latin letters falls back to the key's place (QWERTZ swaps Y and Z). Not with Alt; not for a bare Z. Not while text is edited, a pointer is down, an element is being dragged, in a text area / editable text / text field (see the table), for a key already handled, while the slide is being drawn, or for a held-down key (no repeat). The listener is on the document in the capture phase and is removed when the preview closes.

## 3. What every operation does

| Operation | Step name | Notes |
|---|---|---|
| Move (drag) | Move | the file's elements, the added ones, children of groups alike |
| Resize (handle) | Resize | |
| Text edit (session ends) | Edit text | draft kept on any exit but Escape, as before |
| Style | Change fill colour / outline colour / text colour / text size / font / bold / italic, Reset style, Change style | colour drags merge |
| Add | Add text box / rectangle / ... / icon | selected afterwards; Redo selects it again with the same id |
| Duplicate | Duplicate | a group comes back whole: children, copied relationships, connector ends, inner order, same ids on Redo |
| Delete | Delete | an emptied wrapper group is part of the step; Undo restores the element with its records |
| Arrange | Bring to front / Bring forward / Send backward / Send to back | |
| Layers drag and drop | Move layer | |
| Align / Distribute | Align left ... / Distribute horizontally / vertically | any number of elements, one step |
| Reset (API only) | Reset slide edits | |

Native and added elements go through the same methods and give the same steps with the same names (tested).

## 4. Tests

`tests/undo-redo.mjs` (583 checks): (1) the engine in Node; (2) static guards; (3) the real modules in the page on real scenes: every operation round-trips on original and added elements (undo restores the content exactly, redo restores it exactly, twice over), a sequence of 60 mixed operations is walked down and up checking every intermediate content, groups, copies of copies, deletion of the last shape of a copy, connectors and relationships after Redo, refusals and no-ops, the limit, `clear()`, merging, records are immutable, every method is classified and named, and the file (every zip part), the parsed documents and the original scenes are unchanged at the end; (4) the real UI with the real mouse and keyboard on a desktop screen (each operation above, every key combination, selection and slide restore, the Layers panel with focus inside it, text fields, an entire session undone and redone slide by slide); (5) a phone (touch); (6) page health. `tests/mutations-N5.mjs` (114 mutations: 108 killed with the source guards on and 6 documented as equivalent; with the guards off, the 35 that the guards killed first were run again and 34 are killed by behaviour, the 35th, `r-unsub`, is unobservable and only the guard sees it).

## 5. Limitations (exact)

- The history is per opened preview. Closing it (or opening another deck) starts a new empty one. It is not saved, not shared, not exported.
- At most 100 steps; older steps cannot be undone (counted in `dropped`).
- Colour drags merge when the same colour box of the same element changes again within one second of the last change; a pause longer than that starts a new step. The window is time based.
- Undo / Redo of an element that is on another slide first shows that slide.
- What was selected (an element, or a group chosen on the Layers panel) is selected again after Undo / Redo when it still exists, also when the step was on another slide; if it no longer exists nothing is selected.
- While text is being edited, or in a text field with uncommitted typing, Ctrl+Z is the browser's own; the Undo button always works.
- The controller's `reset()` is one step but nothing in the page calls it.
- Layouts: Ctrl+Z / Y follow the letter typed; Cmd+Y is deliberately not Redo.
- The history engine is deck-wide: an Undo that changes another slide navigates there; it never changes two slides in one step because no operation does.
- Export is not implemented (not in scope); nothing here writes a PPTX.

## 6. Existing assertions changed on purpose

`elements`, `selection`: edit-state's import list now includes `history.js` (the only new import). `elements`, `selection`, `align`, `layers`, `duplicate-delete`: the add row has Undo and Redo (off). `duplicate-delete`: closing the preview removes two document `keydown` listeners (the Duplicate / Delete keys and the Undo / Redo keys) instead of one. No other assertion was changed.
