# Phase E0: foundation

What it is: no new user-visible behaviour. E0 records four approved decisions (ADR-1, ADR-2, ADR-3, ADR-8, in `docs/adr/`), splits the shared analysis helpers out of `js/pptx/design.js` so later phases can import them without the 784-line analysis module, and adds a gate that proves nothing outside the approved file boundary changed.

## Scope (Section 9)

PROTECTED, byte-identical to N6-A: `js/model/{edit-state,history,transform,native-delete,native-layers,native-duplicate,align,textbox,icons,resize-limits}.js`, everything under `js/render/`, `js/ui/`, `js/store/`, `css/`, `vendor/`, `index.html`, `vercel.json`.

ALLOWED and changed: `js/pptx/design.js`; new `js/pptx/util.js` and `js/pptx/resolver.js`; the import lines of `js/model/scene.js` and `js/model/resolve.js`; three guard lines in `tests/selection.mjs`; new tooling, golden test, documentation, and `scripts` in `package.json` (no dependency added, no bundler).

Every other file of the N6-A tree is untouched too (it is not named in Section 9).

## The extraction

| New module | Holds (moved unchanged) |
|---|---|
| `js/pptx/util.js` | Pure helpers and constants, no imports, no DOM: `NS_R`, `DEFAULT_CLRMAP`, `RTL`, `EMPTY_THEME`, `CLASSES`, `median`, `pctile`, `r1`, `r2`, `sizeScale`, `sizeFloors`, `topKey`, `bump`, `tick`, colour maths (`toRgb`, `toHex`, `lumTransform`, `relLum`, `contrast`, `isNeutral`, `over`) |
| `js/pptx/resolver.js` | Resolution of a deck's look, imports only `parser.js` and `util.js`: `clrMapOf`, `hidesMasterShapes`, `colorOf`, `readTheme`, `fillOf`, `readBg`, `phShape`, `fontName`, `runStyle`, `alignOf` |
| `js/pptx/design.js` (784 lines, was 944) | The analysis (`extractDesign` and everything it alone uses), `loadMaster` / `loadLayout`, `DESIGN_VERSION`. It re-exports every name it exported in N6-A, so all 21 existing imports keep working. |

`loadMaster` and `loadLayout` stay in `design.js`: they build the decoration list (`decorOf`), which is part of the analysis, and moving them would drag the analysis into the resolver or create an import cycle. So `scene.js` still imports those two from `design.js`; everything else it used now comes from `resolver.js` and `util.js`. `resolve.js` no longer imports `design.js` at all.

Import graph: `util.js` (none) <- `resolver.js` (+ `parser.js`) <- `design.js`; `scene.js` and `resolve.js` import from all three layers. No cycle.

## Gate and tests

- `node tools/e0-protected-check.mjs` (`npm run e0:boundary`): compares the tree with `tools/e0-n6a-manifest.json` (sha256 of the 238 N6-A files; its tree manifest `ee8989fc...09a9` is the one `baseline.yml` pins) and fails on any protected, frozen or unexpected change.
- `node tests/e0-foundation.mjs` (`npm run test:e0`; `FOOD_PPTX=... ` adds the FOOD deck). Parts: (A) the gate on this tree plus 18 self-tests that edit a copy and require the gate to catch (or, for docs and tools, allow) the change; (B) static guards: `util.js` has no imports and no DOM / storage / network, `resolver.js` imports only `parser.js` and `util.js`, the consumers' import sets, the code lines of `design.js` + `util.js` + `resolver.js` equal the code lines of the N6-A `design.js` (nothing edited while moving); (C) `design.js` still exports the 21 names, as the same functions/objects as the new modules; (D) the analysis of every deck in `tests/fixtures`, `tests/real` and the FOOD deck is identical through the N6-A `design.js` (`tests/golden/ref/design.n6a.js`, never edited) and the current one, on one DOM. Part D needs jsdom (`npm i`); without a DOM it prints `SKIPPED` and does not count.
- `node tools/e0-affected-suites.mjs <changed js files>` (`npm run e0:affected`): which existing suites must run after a change. For the E0 change set it names 17 of the 18 suites (everything except `layers-touch`, whose recorded result is reusable by the rule).

## Decisions made inside the scope

- Split: pure helpers to `util.js`; resolution functions to `resolver.js`; loaders and analysis stay. Chosen because `scene.js` and `resolve.js` only need those names and the loaders depend on the analysis.
- The golden test compares the current code with a frozen copy of the N6-A `design.js` on the same DOM, instead of stored expected files, so it does not depend on which DOM implementation runs it.
- The three guard lines in `selection.mjs` (style-API checks) list `resolver.js` and `util.js`: the style-API-free rule that applies to `design.js` applies to the code moved out of it.
- ADR-1, 2, 3, 8 are documentation only in E0 (`edit-state.js` and `history.js` are protected, and there is no export or AI operation yet).

## Not covered

The browser suites were not re-run on this tree in the authoring sandbox (no Chromium, no jsdom, no network): see `TESTING.md`, section "E0".
