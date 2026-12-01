# Native N1: Alignment & Snap for original PPTX elements

Phase 3.2.7-F gave the elements *made in the preview* six alignment actions and snapping with smart guides. Native N1 extends exactly those tools to the **original elements of the PPTX**. Nothing else changes: the drag, commit, selection, text-edit and edit-state behaviour is the one of 3.2.7-F, and **the original PPTX (every part of the zip, the parsed XML and the Scene Model) is never modified**: an alignment or a snap of an original element is the edit-state's ordinary *move record* (the same one a drag writes), kept in memory for a future export.

## What the person sees
- The **six alignment buttons** (Align Left, Center Horizontally, Align Right, Align Top, Center Vertically, Align Bottom) work on **any selected element**, original or made in the preview, relative to the slide. Shapes, pictures, tables, lines (also flat and flipped), rotated elements (aligned by the box that encloses them, as PowerPoint does), text boxes, elements with a committed resize (aligned by the frame they are drawn in) and children of a group.
- **Snapping while dragging** works for any selectable element, with the same reach (mouse 6 px, pen 8, finger 10 screen pixels), the same magenta guides, the same Alt override, Snap switch, no-memory rule and cancel paths. The snap lines are the slide's edges and centre and the left / centre / right and top / middle / bottom lines of **every other selectable element of the slide**, original or made. Original and made elements snap to each other.
- The **Align panel** is shown on every slide that has at least one element that can be aligned (before: only when the slide had elements made in the preview), with the six buttons off until an element is selected. Its count label now reads **"N added"** (the number of elements made in the preview, which is what Distribute acts on), so it cannot be mistaken for the number of elements on the slide. The Snap button's title, the panel's note and the status lines no longer say "you added" / "never moves elements from the file".
- Status lines are the existing ones: *Aligned “pic” to the left edge of the slide (preview only: not saved).*

## What changed in the code (small on purpose)
- `js/render/selection.js`: `snapped()` no longer asks `edits.isAdded(drag.id)`; its targets come from the new `snapIds()` = every drawn element `selectable()` lets through (so master / layout shapes, groups, hidden elements and undrawn alternates are **not** targets: one rule decides what can be selected and what can be snapped to). `alignSelected()` no longer refuses with `not-added`; its `gone` check (a text box made in the preview that held no text was removed) only applies to made elements. A new read-only getter `selectableCount` tells the page how many elements can be aligned. `madeHere()` is untouched and still feeds Distribute.
- `js/ui/rendered.js`: `syncAlign` enables the align buttons for any selection and passes the new `total`; the "elements of the file cannot be aligned" refusal and the "you added" wording are gone.
- `js/ui/align.js`: shows the panel when `total` or `count` is not 0; label "N added"; wording.
- **Not touched:** `js/model/align.js` (the maths), `js/model/edit-state.js` (a native move was already supported by the 3.2.3 move commit, converted to the parent group's coordinates), the Scene Model, the renderer, the parser, anything that reads or writes XML.

## The PPTX is never touched
The Native N1 tests compare the SHA-256 of every part of the zip before and after 72 alignments and after a 90-step random run, and compare every original element's parsed frame, transform and text in the Scene Model with what was parsed; a real-UI test checks nothing leaves the page.

## Existing tests changed (setup only, no assertion weakened or removed except the ones that stated the old restriction)
- `tests/selection.mjs`: its drag tests measure *exact* distances of original elements, which snapping now (correctly) pulls onto nearby lines. As 3.2.7-F did with Alt in `elements.mjs`, they run with snapping off: the controllers they build get `snap: false` and the real-UI sessions switch the page's Snap button off (`openRendered` / `snapOff`; the two sessions that first check the idle status line switch it afterwards). With snapping off the drag behaves exactly as before: 1297 checks, same as before N1.
- `tests/align.mjs`: the 3.2.7-F snapping checks measure elements made in the preview against the slide and against each other. They now run on **BARE**, a temporary copy of the same fixture whose slides have no shapes of their own (built at the start of the test), so every one of those assertions is unchanged. The checks that said "a file element never snaps / is never aligned / is not a target / the panel is hidden with no element of its own / a file element selected: buttons off" were **inverted** into their N1 counterparts (below); the static guards were rewritten for the new code.
- `tests/mutations-3.2.7F.mjs`: the mutations whose target text changed were updated; the ones that re-created the old restriction are now "Native N1 reverted" mutations; 12 new `n1-*` / `*-total` mutations; a `--nostatic` option (switches the static source guards off in the copy, so a mutation must be killed by a behavioural test).

## Limits
- **Distribute is not extended**: it is not one of the six alignment actions, and still spaces only the elements made in the preview (original elements are never moved by it; the tests check it).
- Alignment is relative to the slide, one element at a time (no multi-selection, no align-to-each-other, as before). A group is not selectable (as before): its children are aligned and snapped individually, never the group as a whole.
- A rotated element is aligned and snapped by the box that encloses it, not by its own unturned edges.
- **Snapping is on by default, so dragging an original element near a line now pulls it onto the line** (Alt or the Snap button gives the old free drag). That is the requested feature but it is a visible change of how original elements drag.
- On a busy slide a drag can show many guides at once (one per shared line); there is no cap. Per pointer move the work is proportional to the number of elements; it was not measured on slides with hundreds of elements.
- An original element whose position cannot be resolved (no frame anywhere in its slide, layout or master) is refused by the edit-state, as for a drag: the status line says *This element could not be aligned.*
- Aligning ends an inline text edit of the selected element first (the draft is committed as usual).
- Preview only: nothing is saved or exported, no undo, as in 3.2.7-F. Chromium (Playwright) only; desktop and a 390 px touch viewport; the analysis suite (`tests/analysis.mjs`) was not run because `jsdom` is not installed in this environment.

## Tests
See the Native N1 section of TESTING.md for the numbers.
