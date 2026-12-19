# Phase E1: identity and effective state

Builds on E0 and on the accepted ADR-1, 2, 3, 8 (`docs/adr/`); none of them is reopened. E1 does not export, does not enforce approval thresholds and does not store patches (those are later phases).

The E1 work order was not available to the author. The scope below is what the request named (stable non-reusable ids, one authoritative effective state, immutable original, no loss of unsupported content, N1-N6 intact); the file boundary is the E0 one narrowed to what that needs.

## 1. Identity (ADR-2)

**What an id is** (unchanged, so every id of every existing deck is the same as in N6-A): `<part>#<cNvPr id>` for an element that has an id in the file; `~k` appended when the file repeats an id (made unique, flagged `idIssue`); `<part>@<path>` for an element the file gives no id. Ids of the file are never renumbered.

**The reuse that existed.** The edit-state made a new element's id as "highest id on the slide + 1" (`makeAdded`, and the copy path of Native N4 for shape ids and for `rIdN` relationship ids). After the element with the highest id was removed (`removeAdded`), undone, or after `clear()`, the next new element got the same id again, so a reference to the removed element pointed at a different one.

**The ledger** (`js/model/identity.js`, wired into `edit-state.js`): every shape id and relationship id ever issued on a slide part is remembered for the life of the open deck. A new number is above every id of the slide and above the highest number ever issued; it is never rolled back (Undo, Redo, removal and `clear()` do not give a number back; the ledger is not one of the history slots). For a deck where nothing was ever removed the ids are exactly the ones N6-A made (first mint = highest id + 1). `edits.idLedger()` returns a plain, JSON-safe copy; `createEditState({ idLedger })` continues above a saved one; `edits.wasIssued(id)`.

**The manifest** (`identity.js`, `effective.js`): `buildManifest()` / `effectiveManifest(doc)` list every live element with its id and a fingerprint (kind, tag, name, placeholder, geometry, the start of the text; not position, size or style). `matchIdentity(manifest, elements)` says which old id is which element in a deck read back from a file: by id, else by unique fingerprint, else in order among equal ones; anything it cannot match with confidence is reported (`missing`, `appeared`, `ambiguous`), never guessed. No export exists yet; this is the part export will use.

## 2. Effective Document State (ADR-1 determinism, ADR-3 equivalence)

`js/model/effective.js`: `effectiveDocument(parsed, edits)` is the one composition of the file and the committed edits, as frozen plain data: per slide the live elements bottom to top (id, origin `file` / `added` / `clone`, kind, name, parent / children, z, own frame, drawn box and bounds, effective text and `plain`, effective style, which edits apply, support notes) and the removed ones (ids stay named, so stay taken). It builds the scene exactly as the renderer does (`sceneInputs()`: added, deleted, rotations; then `resolveScene`) and reads text, style, frame, z and flags only through the accessors the UI uses (`effectiveStyledText`, `effectiveStyle`, `frame`, `layerZ`, `get`, `getResize`, `has*`). It never writes: parsed documents, scene XML, package parts and the edit-state are only read; unknown, unsupported and unplaced elements stay in the state with their `support` and `reasons`. Cached per edit-state and content version.

Also: `effectiveSignature(doc)` (equal content, equal signature: the check ADR-3 needs for "effective-scene equivalence"), `diffEffective(a, b)` (what differs; its counts are the numbers ADR-8 counts: modified existing elements, slides touched, removed), `getEffective(doc, id)`, `openDocument(parsed)` (headless: write through `edits`, read `effective()`).

**Consumers.** Headless / AI operations and a future export read `effectiveDocument()` only. The renderer and the panels keep reading the accessors of the edit-state, which `effective.js` composes without a second implementation; `tests/e1-identity.mjs` proves for every element of a heavily edited deck that the state equals those accessors, and checks that `js/ui/rendered.js` still builds its scenes from exactly the records `sceneInputs()` names. The renderer was not rewired to read `effective.js` directly (that would change protected UI files, with no browser here to prove it).

## 3. The one intended behaviour change

An id is not reissued after a removal. One existing test line asserted the opposite as a setup step (`tests/native-layers.mjs`, N3 "an id that is used again after a removal does not inherit the old place": `Y.id === X`). It now asserts that the new id is different and higher. The rest of that block, and the `removeAdded` scrub it protects (`!hasStack`, the `e3` record check), stand unchanged. Other existing assertions on ids (`elements.mjs` "never reused", `native-delete` "next id above", `native-duplicate` literal ids) are consistent with the ledger because the first id minted is unchanged.

## 4. Files

New: `js/model/identity.js`, `js/model/effective.js`, `tests/e1-identity.mjs`, `tools/e1-boundary-check.mjs`, `tools/e1-e0-manifest.json`, `tools/e1-differential.mjs`, `tools/e1-verify.mjs`, this document. Changed: `js/model/edit-state.js` (the ledger lines only), `tests/native-layers.mjs` (one line), `tests/e0-foundation.mjs` (its gate also reads the E1 boundary), `package.json` (scripts), `README.md`, `PROJECT_HANDOVER.md`, `TESTING.md`, `docs/adr/README.md`. Everything else is byte-identical to E0 (`node tools/e1-boundary-check.mjs`).

## 5. Verification

- `node tests/e1-identity.mjs` (`npm run test:e1`): ledger and identity on their own, the ledger inside the edit-state (including a 600-operation seeded run: no id made twice, ids only go up), copies (shape and relationship ids), the effective state against the accessors, immutability of the file (bytes, parsed slide documents, package parts), determinism and replay (undo everything = the untouched file by signature, redo everything = the final state), diff, manifest, headless use, preservation of unsupported content, and the E1 boundary gate with 21 self-tests.
- `node tools/e1-differential.mjs <E0 tree> <E1 tree>` (`npm run e1:differential`): the same seeded sequences of edits on both trees, compared step by step; they must agree until the E0 tree reissues an id or falls back below an id it issued, which is the intended difference; any other difference, or an id the E1 tree makes twice, fails.
- `node tools/e1-verify.mjs` (`npm run e1:verify`) runs all of the below plus the existing suites in one go and writes a report outside the project (header of the file for the variables it needs).
- The existing suites that can be affected must be run in a browser: `node tools/e0-affected-suites.mjs js/model/edit-state.js js/model/identity.js js/model/effective.js` lists them (see `TESTING.md`, "E1").
