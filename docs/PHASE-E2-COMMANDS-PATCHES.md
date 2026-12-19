# Phase E2: Commands and patches

Implements ADR-1 (commands plus authoritative patches) on top of E1 (identity and the Effective Document State). No UI change, no change to
the N5 history, no E3 / E4 work.

**Inputs that were available:** the E1 project (the ZIP, its report and its verification runner), E0's accepted ADRs (ADR-1, 2, 3, 8) and the E1 phase
document. **Not available:** the E2 Work Order, the roadmap and an E2 file boundary. The boundary used is the E1 one, narrowed to what this needs
(`tools/e2-boundary-check.mjs`), and the decisions it forced are listed under "Decisions to confirm".

## What was built

| File | What it is |
|---|---|
| `js/model/patch.js` | Pure functions, no imports. The patch format, `buildPatch`, `applyPatch` (forward and back), `invertPatch`, `checkPatch`, content and record checks, checksums, schema versions and migrations. |
| `js/model/command-registry.js` | Pure. `createRegistry()`; definitions are checked and frozen; `checkArgs` checks and normalises arguments. |
| `js/model/command-set.js` | The 18 built-in commands, each calling the edit-state operation the UI gesture calls. |
| `js/model/commands.js` | `createCommandLog(parsed)`: `execute`, `undo`, `redo`, `load`, `journal`; `readJournal`; `replayJournal`. |
| `js/model/edit-state.js` | **Two new methods, 18 lines, every one marked `// E2`, nothing changed or removed:** `contentSnapshot()` and `applyContent(slots, issued, label)`. |

## The model in one paragraph

A **command** is a named, versioned intent with declared arguments (`selection.align { ids, mode }`). To run it, a throw-away **copy** of the deck's
edit-state is made; the command runs on the copy through the ordinary edit-state methods; if it is refused or throws, the copy is dropped and the deck
was never touched (all or nothing, however many operations, e.g. `batch.run`). The **patch** is the exact difference between the content before and the
copy's content after. It is applied to the deck's edit-state with the same `applyPatch` that undo, redo and replay use, as one N5 history step named like the
command. Execution, undo, redo and replay are therefore one operation on one kind of data, and they cannot drift apart. The journal keeps the command (for
display and audit) beside the patch (the authority). **Replay applies patches only and never runs a command; it does not even need the registry.**

## Patch (schema 1)

```
{ schema: 1, kind: 'sf-patch',
  slots:  { <slot>: { ops: [ { key, before, after } ], order?: { before: [key...], after: [key...] } } },   only slots that changed
  ledger: { shapes: { part: [n...] }, rels: { part: [n...] } },                                             only when ids were issued
  digest: '<16 hex>' }
```

- `<slot>` is one of the eight slots of the edit-state: `moves resizes texts styles added deleted stacks rotations`.
- `before` / `after` are the **exact records** (`null` = did not exist / is gone). Nothing is recomputed on apply.
- **Order.** The key order of a slot is part of the content (stacking order of elements made in the preview, order of deletions, layer stacks). `order` is written
  only when the ops alone do not give it, in either direction: a reordering with no record changing (`added` reordered), a deletion from the middle (its undo
  must put the element back in the same place), a creation in the middle. When written it holds the complete order both ways.
- **Determinism.** Ops are listed in one fixed order (old keys in their order, then created keys in their order); the same input gives the same patch byte for byte.
- **Preconditions.** `applyPatch` checks every `before` (canonical comparison) and any `order.before`, changes nothing when one fails and returns `conflict`.
  A patch applied twice is refused.
- **Ledger.** The E1 id ledger is monotonic, so an inverse patch issues nothing, and a patch carries only the numbers that were new when it was made.
  The journal also stores the ledger as a whole, so the ids of a step that was undone and dropped stay issued after a replay.
- **Checks on a patch from outside:** shape, unknown fields, each record (id equals its key, a part, finite numbers), the checksum. The checksum finds damage; it is
  not a signature.
- **Versions.** `PATCH_SCHEMA = 1`, `JOURNAL_SCHEMA = 1`. A reader accepts the current version, steps an older one up through `PATCH_MIGRATIONS[n]` /
  `JOURNAL_MIGRATIONS[n]`, and **refuses a newer one** (`future-schema`) instead of reading part of it. The migration chain is implemented and tested with
  synthetic registries; there is no real older format yet, so both real tables are empty.

## Journal (schema 1)

`{ schema, kind: 'sf-command-journal', base: { content, ledger, signature }, cursor, ledger, entries: [ { seq, label, command: { name, version, args }, intent, result, patch, digest: { before, after }, effective?: { before, after, impact } } ] }`

- `args` are the **normalised** arguments (keys in the order the definition declares), so the same intent is recorded the same way. A nudge keeps its relative
  intent (`dx: 5`); its patch holds the exact absolute result.
- `digest` = checksum of the whole content before and after the step. `readJournal` requires them to **chain** (each step starts where the one before ended,
  the first at `base.content`): steps cannot be swapped, dropped or inserted without being found.
- `effective` = the E1 `effectiveSignature` before and after, and the counts of `diffEffective` (`added removed modified modifiedExisting slides`, the numbers ADR-8
  uses). Turn it off with `createCommandLog(parsed, { effective: false })`.
- `seq` numbers are never reused, not after an undo and a new step either.

## Undo, redo, replay

- `undo()` applies the inverse patch after checking that the content is exactly what the step ended with (otherwise `conflict`, nothing changes). `redo()` mirrors it.
  A new command after undos ends the redo branch.
- `replayJournal(parsed, journal)` (or `log.load(journal)` on a log with no steps) replays the **applied** steps (up to `cursor`) onto a copy, checking before each
  step the content checksum, after it the content checksum, and the effective signature where recorded. All or nothing. The undone steps stay available to redo.
  A replayed log exports the very same journal.
- Calls are **queued**: `execute`, `undo`, `redo`, `load` run one at a time in call order. A change made to the edit-state by anything else while a command is running is
  detected and the command is refused (`conflict`).

## The built-in commands (`registry.list()` has the argument specs)

`element.move` `element.nudge` `element.resize` `element.rotate` `element.flip` `element.reset` `text.edit` `text.set` `style.set` `element.add` `icon.add`
`element.duplicate` `element.delete` `layer.arrange` `layer.place` `selection.align` `selection.distribute` `batch.run`

`selection.align` and `selection.distribute` measure the **drawn bounds in the Effective Document State** (rotation, resize and every edit included) and move each
element by the shift that puts it on the line (offsets kept to 3 decimals, as the UI does). `batch.run` is an ordered list of the others as one step (no nesting).

## Integration with E1 and with N1-N6

- The effective state is what a journal entry records, what align / distribute measure, and what a replay is checked against.
- Every command is **one** N5 history step, named like the command; a journal undo is one step named "Undo <label>". So the UI's Undo / Redo and the
  journal stay consistent as long as only one of them is used at a time; the journal refuses (`conflict`) to undo a step whose content was changed by something else.
- N1-N6 behaviour is reused, not re-implemented: every command calls the edit-state method the UI calls. `edit-state.js` has the 75 methods of E1 with the same
  arities plus two.
- The original is immutable (the bytes of every package part and the parsed slide documents are unchanged after commands, undo, redo and replays), and unsupported
  OOXML stays in the effective state with its support notes; arrange commands refuse an element the editor cannot move instead of guessing.

## Decisions to confirm (the E2 Work Order and roadmap were not available)

1. **Two histories.** The UI's N5 history is untouched and still snapshot based (`history.js` and `js/ui` are protected, and no E2 boundary allowed them). ADR-1 says
   "all replay patches": here the command layer does; N5 records each command as one step. Moving the UI's own Undo / Redo onto patches would mean changing protected files.
2. **Not wired into the UI.** Nothing in `js/ui`, `js/render`, `js/views` or `js/store` imports the new modules (checked by a test). The command layer is the
   headless / AI path, as `effective.js` was in E1.
3. **Storage of a journal** is not done: `journal()` returns plain JSON; where it is kept is a later step (as with the E1 ledger).
4. **Approval (ADR-8) and baseline promotion (ADR-3)** are not implemented; the entries carry the numbers they need.
5. **Cost.** A command builds a copy of the content and, with `effective` on, one effective document (all slides); checksums are over the whole content. Fine for the
   decks tested (5 to 15 slides); a very large deck would show it. `effective: false` removes the effective-state cost.

## Tests

`node tests/e2-commands.mjs` (parts A to E in Node without a DOM; part F, the real decks, runs `tests/e2-core.mjs` in the page of headless Chromium, so it needs Playwright).
`SF_NOBROWSER=1` skips part F on purpose; `SF_NOSTATIC=1` skips the static guards and the file gate (used by the mutation run).
`node tools/e2-mutations.mjs` breaks the code in 38 ways and checks that the test notices. `node tools/e2-boundary-check.mjs` is the file gate.
`node tools/e2-verify.mjs` runs everything (see its header).

Chromium is used rather than jsdom for part F because it needs no stand-in and tests the real parser, scene and renderer path; the Node parts need nothing.

## Existing tests that were already failing (found by running the browser suites, which the E1 sandbox could not)

Running the 17 existing browser suites on the E1 tree, before touching anything, showed **4 failed assertions in 3 suites, identical on the E1 tree**. None is a defect of the application: each
pins source that was changed on purpose and never updated. They were fixed by updating the assertion (never the app), each in lines marked `// E2`, and the E2 gate allows exactly that and nothing more
(`tests/undo-redo.mjs`, `tests/elements.mjs`, `tests/native-delete.mjs`).

| Suite | Assertion | Why it failed on E1 | Fix |
|---|---|---|---|
| undo-redo | edit-state imports exactly ... | E1 added `import ... from './identity.js'` | `./identity.js` added to the pinned list |
| undo-redo | every method of the edit-state is classified | E1's `idLedger`, `wasIssued` (and now E2's `contentSnapshot`, `applyContent`) were in no list | the first three are read-only; `applyContent` records its own history step (`history.run`) |
| elements | textbox.js imports only icons.js; edit-state.js imports ... | same `identity.js` import | `./identity.js` added to the pinned list |
| native-delete | a scene is rebuilt when ... (`sigOf`) | Native N6-A added `edits.rotationsFor(part)` to `sigOf` in `js/ui/rendered.js` | the pattern now includes it |

After the fix every suite is at its recorded count (see the report). The E1 report's note that the 17 existing suites "still have to be run" applies to E1; they were run here.
