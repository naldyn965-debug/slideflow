# Phase 3.2.7-C: Element Library

The Rendered tab has an **Icons** button next to the add buttons. It opens a small floating panel: a search box, category chips and a grid of icons. Choosing an icon inserts it in the current slide, selected, as an ordinary shape: it can be moved, resized, recoloured (Fill) and removed with the systems that already exist. Preview only: nothing is saved or exported; added icons live while the deck is open (like the shapes of 3.2.7-B).

## Icon source and licence (attribution is required)
- **Font Awesome Free 7.3.1, Solid style**, by Fonticons, Inc. (https://fontawesome.com). The icons are licensed **CC BY 4.0** (https://creativecommons.org/licenses/by/4.0/); the fonts are SIL OFL 1.1 and the code MIT, neither used here.
- The full licence text of the download is in `third_party/font-awesome/LICENSE.txt` (copied unchanged by the generator).
- **Attribution** is shown in the panel's footer (name, version, style, licence, both linked) and in the header of `js/data/icon-library.js`. **Changes made** (CC BY asks for a note): a subset of 507 icons in 16 categories; per icon only the path data, the view box, the label and the search terms are kept; icons whose contours overlap are cut into parts (below); 154 glyphs that reached outside their view box (e.g. Star, by 6%) are moved inside it and the view box is enlarged by the same amount, so the selection frame encloses the glyph.
- Nothing is fetched from a CDN: the icons are a same-origin module, loaded when the panel is first opened (dynamic import; CSP `script-src 'self'`), so the app itself does not carry them (about 400 KB).

## How it fits (nothing new for selection, move, resize, style or rendering)
- **An icon is a native shape.** `addIcon(scene, icon)` in `js/model/edit-state.js` makes a record `{ kind: 'icon', icon, label, vb, d, x, y, w, h, … }` with the same id/name/number rules as `addElement` (a shared `makeAdded`). `js/model/textbox.js` builds the detached `p:sp` of a record: `a:custGeom` (one `a:path` per part: moveTo / lnTo / cubicBezTo / quadBezTo / close, integer coordinates), fill theme accent 1, outline `noFill`, `descr` = the label (alt text). `scene.js` walks it after the file's own elements; the renderer draws the custom geometry; the selection controller hit-tests, moves and resizes it; the style bar shows **Fill** (the outline and the text controls are off, as for any shape without them). The file's XML and zip are never touched (SHA-256 per part is checked).
- **`js/model/icons.js`** (pure, imports nothing): `parsePathData` (SVG path data: M L H V C S Q T A Z, relative and absolute, implicit repeats, packed arc flags, arcs converted to cubics of at most 45 degrees, a command after a close starts a new subpath), `iconPathSpec` (whole numbers: view box unit x 100; cached), `validateIcon`, `iconFrame` (the longer side is 20% of the slide's shorter side, centred, the next elements offset 4% down and right, cycling every 6), `searchIcons` (every word must match; ranking: label starts with it, a label word, a search term (listed more often = better), inside a term from 3 letters; ties: shorter label; only punctuation typed finds nothing; regular-expression characters are plain characters).
- **`js/ui/element-library.js`** is only the picker: `elementLibrary({ onInsert })` returns `{ button, panel, open, close, toggle, setEnabled, isOpen, dispose }`. DOM calls only (no innerHTML, no style attribute); keyboard: Enter / Space on Icons opens, arrows move between icons (roving tab stop), Enter in the search box inserts the first match, Escape clears the search, then closes the panel and returns focus to Icons (the dialog stays open and never sees these keys). `rendered.js` wires it: `addIcon()` ends any edit, calls `edits.addIcon`, selects the new element and redraws; the Icons button is off while a slide is being drawn.
- **Layout.** The panel floats under the add row (`position: absolute`): opening it moves nothing, and its height is limited to the room under it inside the dialog (one CSS custom property, set through the CSS object model, which the CSP allows). On phones the chips scroll sideways, tiles and chips are touch size, the search box is 16 px (no iOS zoom) and is not focused automatically on a touch screen.

## Fill-rule independence
Font Awesome draws with the non-zero rule and overlaps contours on purpose (a roof over a wall). PowerPoint may fill one `a:path` with even-odd, which would cut holes where contours overlap. `tools/make_icon_library.py` therefore classifies every contour by winding number (solid part / hole / redundant), makes each solid part (with its holes) a separate path (`|` in `d`) and drops redundant contours. `tools/check_icon_library.mjs` and `tests/elements.mjs` verify in Chromium, for all 507 icons, that every part fills identically under non-zero and even-odd and that all parts together equal the original.

## Regenerating the library
```
npm i @fortawesome/fontawesome-free            # any folder; the version is read from its package.json
python3 tools/make_icon_library.py --fa <path>/node_modules/@fortawesome/fontawesome-free
node tools/check_icon_library.mjs   --fa <path>/node_modules/@fortawesome/fontawesome-free
```
The generator needs Python with `fontTools` and `PyYAML`; the checker needs Playwright's Chromium. Categories are the curated lists at the top of the generator. Icons that cannot be made independent of the fill rule are left out (`--exclude-file`); none of the 507 is.

## Limits
- A resized icon is stretched freely like any shape (no proportion lock yet); no rotation or flip; no outline (an outline would show the seams of the parts of overlapping icons); the default colour is the deck's accent 1.
- Solid style only (one consistent set); search terms are English; the list is curated (507 of about 1,400 free icons), not the whole set.
- The panel closes after each insert (insert several by reopening it); while it is open it covers the style bar.
- Preview only: no save or export, and no undo; icons are removed with Remove.
- Chromium (Playwright) only: desktop and a 390 px touch viewport; no Safari / Firefox / screen-reader testing.

## Tests
`node tests/elements.mjs` (new): path converter, validation, frame, search; library data and licence; every icon through the real scene and renderer compared with its source path; real UI on desktop and on a phone; failing load; page health. Results: elements 189, selection 1297, render 675, e2e 108; 35 of 35 mutations killed (`node tests/mutations-3.2.7C.mjs`). Details in TESTING.md.
