# Phase 3.2.7-F: Alignment & Snap

> **Updated by [Native N1](PHASE-N1-NATIVE-ALIGNMENT-SNAP.md).** This page describes the phase as delivered. Native N1 later lifted its "elements made in the preview only" restriction: the original elements of the PPTX are now aligned, snap and are snap targets too, and the Align panel is shown on any slide that has an element that can be aligned. Where a statement below says otherwise it is marked *(superseded by N1)*. Distribute is unchanged.

In the Rendered tab, the elements made in the preview (text boxes, the five shapes, icons) can be **aligned to the slide**, **distributed with equal gaps**, and they **snap with smart guides while dragged**. Preview only: nothing is saved or exported, and the elements of the PPTX file are never aligned, snapped to or moved by any of this *(superseded by N1: they are aligned and snapped in the preview, still never written to the file)*.

## What the person sees
- An **Align** panel under the Layers panel, **hidden while the slide has no element of its own** (like Layers) *(N1: hidden only when the slide has nothing that can be aligned)*. It holds:
  - six buttons that act on the **selected** element, relative to the **slide**: **Align Left**, **Center Horizontally**, **Align Right**, **Align Top**, **Center Vertically**, **Align Bottom**. They are off when nothing is selected, when a **file element** is selected *(superseded by N1: on for any selected element)*, and while a slide is being drawn;
  - **Distribute Horizontally / Vertically**: give **all the elements made on this slide** equal gaps between neighbours. They need **three or more** elements (off with fewer);
  - a **Snap** switch (a toggle button, `aria-pressed`, on by default).
- **Smart guides.** While an element made in the preview is dragged, its left / centre / right and top / middle / bottom lines snap onto the slide's edges and centre and onto the same lines of the other elements made on the slide, when one is within **6 px (mouse), 8 px (pen) or 10 px (finger)** on screen. Thin magenta guides show every line the element now lies on (a slide line runs the whole slide; a line shared with another element runs from one to the other). They disappear when the drag ends, however it ends.
- **Intentional movement is never blocked.** The reach is a few *screen* pixels (so the same at every zoom); the snap is worked out again from the pointer on every move and has **no memory**, so outside the reach the element is exactly under the pointer and leaves a line the moment the pointer does. **Hold Alt** (also pressed or released in the middle of a drag, and the release never makes the element jump) or press **Snap** to move freely. Escape, a cancelled pointer, selecting another element or closing the dialog cancel a snapped drag like any other. Resizing does not snap.
- After an align or distribute the element stays selected, its outline and its Layers row stay, and the status line says what happened (“Aligned “Oval 2” to the left edge of the slide (preview only: not saved).”, “Distributed 4 elements horizontally with equal gaps of 52.5 pt …”, or why nothing happened: already aligned, already evenly spaced, fewer than three elements, the elements are wider together than the space they cover).

## How it fits (the drag system is reused, nothing is duplicated)
- **Maths: `js/model/align.js`** (new, pure: no import, no DOM). `alignShift`, `distributeShifts`, `snapMove`, `guidesFor`, `aabb`, `boxFrom`, all in slide points. Distribute: order by left (top) edge, first box stays, the span ends at the furthest right (bottom) edge, sizes unchanged, equal gaps; refused (`no-room`) when the boxes together are wider than the span.
- **Controller: `js/render/selection.js`.** `boxAt(id)` measures an element as drawn now (file frame + resize shift + the preview offset, enclosed). While a move drags, `follow()` takes the pointer's offset (already clamped as before), asks `snapMove` for the shift and sets the result through the **same `setOffset`** as before; the move is committed by the **same `edits.commit`** on release. `align(mode)` and `distribute(axis)` use the controller's own offsets too: `applyOffsets` = `setOffset` + `edits.commit` for each element, **all or nothing** (a refusal puts the earlier ones back). So rendering, selection, layers and the edit-state cannot disagree, and no redraw is needed (a redraw from the edit-state gives the same boxes: tested).
- **Subject and targets are only elements made in the preview** (`edits.isAdded`). A file element is dragged exactly as before (no snap, no guides), is never a snap target and is refused by `align` (`not-added`) *(superseded by N1: any selectable element is a subject and a target; `not-added` no longer exists)*. `edit-state.js` is unchanged: an alignment is just a move.
- **Page, `js/ui/rendered.js`:** `alignSelected`, `distributeSlide`, `setSnap` call the controller and write the status line; `syncAlign` fills the panel after every selection change and draw; the Snap switch is kept by the page and handed to every controller (`snap` option).
- **Panel, `js/ui/align.js`** (new): DOM calls only (no `innerHTML`, no inline style, no field); imports only the DOM helper. Guides: `.sf-guides` / `.sf-guide` in `css/render.css` (pointer-transparent, `aria-hidden`, positioned in slide units through the CSSOM).

## The PPTX is never touched
The tests compare the SHA-256 of every part of the zip and the drawn DOM and `z` of every file element before and after a 90-step random run of drags, aligns, distributes and redraws.

## Existing tests changed (two helpers, no assertion weakened)
- `tests/elements.mjs`: its `dragBy` helper now holds Alt: those checks measure an *exact* distance with other elements made earlier lying close, which snapping (correctly) pulls onto their lines.
- `tests/layers.mjs`: its `at()` helper brings the point back on screen first: the dialog now scrolls further when a layer button is clicked (the Align panel makes it longer), which moved the slide out of view.

## Limits
- **Alignment is relative to the slide only**, and works on one element at a time (no multi-selection, so no "align to each other"). Distribute acts on **all** the elements made on the slide, not on a chosen subset.
- **Snapping while dragging only**: no snapping during resize, no snap to equal spacing, no snap to file elements (they are not targets by design) *(superseded by N1)*, no keyboard nudge.
- Alt-drag is taken by some Linux window managers (they move the window): use the Snap button there. A bare Alt press while dragging is suppressed so browsers do not open their menu.
- Equal gaps are measured between the elements' frames (outlines' stroke width is ignored, as in PowerPoint's Distribute).
- Preview only: no save, no export, **no undo** (an align cannot be taken back except by moving the element).
- The Align panel sits under the Layers panel, so on a phone it is below the layers list.
- Chromium (Playwright) only: desktop and a 390 px touch viewport; no Safari / Firefox / screen reader testing.

## Tests
`node tests/align.mjs` (new). Mutation runner: `node tests/mutations-3.2.7F.mjs [--jobs N] [--only id,id]`. Results: align 220; duplicate-delete 174, elements 189, selection 1297, layers 136, render 675, e2e 108 passing; 105 of 115 mutations killed, 10 documented as equivalent, 0 real survivors. Details in TESTING.md.
