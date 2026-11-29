# Phase 3.2.7-D: Duplicate & Delete

In the Rendered tab, the elements made in the preview (text boxes, the five shapes, icons) can be **duplicated** and **deleted** with two buttons and the keyboard. Preview only: nothing is saved or exported, and the elements of the PPTX file are never copied or removed.

## What the person sees
- Two buttons in the row under the add buttons: **Duplicate** (title "Duplicate the selected element (Ctrl+D, or Cmd+D on a Mac)") and **Remove** (title now names Delete). Both are off until an element made in the preview is selected, and off while a slide is being drawn.
- **Duplicate** (button, Ctrl+D or Cmd+D): the copy has the same size, text, icon and colours as the original *as it looks now* (a moved, resized, restyled or re-typed original is copied as it is), sits **4% of the slide's shorter side (21.6 pt on a 16:9 slide) down and to the right**, and is selected. The status line says "Duplicated “A” as “B” (preview only: not saved)". Duplicating the copy steps further down and right. When the step would leave the slide (right or bottom edge) it goes left / up instead.
- **Remove** (button, Delete or Backspace): the element and everything kept for it (move, resize, style, text) is dropped, nothing is selected. This is the existing Remove, reached by one more route.
- A file element selected + Ctrl+D / Delete / Backspace: nothing changes; the status line says the elements of the file cannot be duplicated / removed (only elements added in the preview can). The keys are still taken from the browser (no bookmark dialog, no "back").
- An empty text box (nothing but white space) cannot be duplicated (status line says so).

## How it fits (nothing duplicated, nothing new for rendering)
- **Model, `js/model/edit-state.js`**: `duplicateAdded(scene, id)` is the only place a copy is made. It reads the element's *effective* frame (`frame(id)`: record + committed move + resize), computes the offset, and creates the copy with the shared `makeAdded` (so a copy gets a free xml id above every id in use, the name `Label n`, and the same checks as any new element). The text (`paras`), the icon (`icon, label, vb, d`) and the style record (`copySt`) are copied; the copy has **no move or resize record** (its record frame already is the final frame). Refusals are `{ ok: false, reason }` with nothing changed: `not-added` (an element of the file, unknown id), `no-slide`, `wrong-slide`, `empty-text-box`. Deleting stays `removeAdded`.
- **Rendering**: a copy is an ordinary added record, so scene, renderer, selection controller and style bar draw and handle it exactly as a new element. No new renderer code.
- **Page, `js/ui/rendered.js`**: `duplicateSelected()` and `removeSelected()` are the only two actions; the buttons and the keys both call them. `duplicateSelected` ends a text edit first (the typed text is kept and copied), calls the model, selects the copy and draws again. `setActs(id)` enables / disables both buttons.
- **Keys**: one `keydown` listener on `document`, added when the panel is built and removed in `dispose()` (no listener is left after the dialog closes).

| The key is ignored when | Why |
|---|---|
| already `defaultPrevented`, or an IME is composing | another handler (or the input method) owns it |
| the Rendered tab / panel is hidden, or the panel is detached | nothing visible to act on |
| nothing is selected | the browser keeps its own use of the key (not default-prevented) |
| a pointer is down (a drag or resize in progress) | the gesture finishes normally |
| a text edit is in progress (`sel.editing`) | typing keeps its keys |
| the target is an input, textarea, select, `[contenteditable]`, the library panel or the style bar | fields keep their keys |
| the target is outside the dialog | another dialog or page area is in front |
| other modifiers (Shift / Alt / Ctrl+Shift / Ctrl+Alt / Cmd+Shift, Ctrl+Delete ...), a plain D | not our shortcut |
| Ctrl/Cmd+D is auto-repeated | a key held down makes one copy |

Ctrl/Cmd+D is recognised by `key` `d` or by the physical key (`code` `KeyD`), so it works on a layout without a Latin D (Arabic).

## The PPTX is never touched
Duplicating and deleting only change the temporary edit-state. The tests compare the SHA-256 of every part of the zip before and after, and compare the drawn DOM of every file element (ids, blob URLs and selection styles normalised) before and after a long chain of duplicates and deletes.

## Limits
- Preview only: no save, no export, **no undo** (a removed element is gone; duplicate it from the others or add it again).
- Only elements made in the preview: the elements of the file cannot be duplicated or removed (a later phase may add hiding them).
- One element at a time (no multi-selection); the copy always goes down and right (up / left at the edges); a slide so full of copies that a step cannot fit just stays at the edge.
- Ctrl+D with the focus on a style-bar control or in the library panel does nothing to the element (those controls keep their keys); click the element first.
- Chromium (Playwright) only: desktop and a 390 px touch viewport; no Safari / Firefox / screen reader testing; no real Cmd key (Meta is simulated).

## Tests
`node tests/duplicate-delete.mjs` (new, 174 checks), plus the two button-list assertions updated in `elements.mjs` / `selection.mjs`. Mutation runner: `node tests/mutations-3.2.7D.mjs [--selection] [--jobs N] [--only id,id]`. Results: duplicate-delete 174, elements 189, selection 1297, render 675, e2e 108; 47 of 50 mutations killed, 3 documented as equivalent. Details in TESTING.md.
