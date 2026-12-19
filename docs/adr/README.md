# Architecture decision records (E0; status updated in E1, E2 and E3)

| ADR | Decision | Status |
|---|---|---|
| [ADR-1](ADR-1-commands-and-authoritative-patches.md) | Commands plus authoritative patches | Accepted |
| [ADR-2](ADR-2-identity-preservation-and-manifest.md) | Preserve element IDs; identity manifest | Accepted |
| [ADR-3](ADR-3-immutable-original-and-baseline-promotion.md) | Immutable original; baseline promotion rules | Accepted |
| [ADR-8](ADR-8-approval-thresholds.md) | Approval thresholds for AI operations | Accepted |

ADR-4 to ADR-7 are not part of E0 and are not recorded here.

**Provenance.** These four decisions were approved before E0 and are recorded here as they were restated by the project owner when E0
started. The text of the original E0 Work Order was not available to the author, so each record states the decision and what follows
from it as given and adds no rule of its own. Where a detail is not given (for example the field names of a patch), the record says
that it is open and leaves it to the phase that implements the decision.

**What E0 implements.** E0 records the four decisions and prepares the code base (the `util.js` / `resolver.js` extraction, the file-boundary
gate, the golden test). It implements none of them in code: `edit-state.js`, `history.js` and the stores are protected files in E0.

## Where each decision stands (after E3)

| ADR | In code |
|---|---|
| ADR-1 | **Implemented in E2** for the command layer (E3 writes the resulting records into the package; replayed and undone states export byte-identical files): a registry of named, versioned commands (`js/model/command-registry.js`, `command-set.js`), authoritative patches with exact before / after records, the order of every slot and a schema version (`js/model/patch.js`), and an execution layer with an ordered journal, undo / redo and replay of patches only (`js/model/commands.js`). The UI's own N5 history (`history.js`) is still the snapshot history it was: it records a command as one step, but it does not itself replay patches (see `docs/PHASE-E2-COMMANDS-PATCHES.md`, "Decisions to confirm"). |
| ADR-2 | Ids preserved and never reissued (id ledger, E1); a patch carries the ids a command issued and a replay issues them again, so the ledger of a replayed deck is the original's. Identity manifest and best-effort matching: `js/model/identity.js`, `effectiveManifest`. |
| ADR-3 | Effective-state equivalence (`effectiveSignature`, `diffEffective`) is what a journal records and a replay checks, step by step; the original and unsupported content are only read, never changed (tested after commands, undo, redo and replay). **E3** writes the edits into a new .pptx and validates it by re-import against the effective scene; baseline promotion (`js/export/safe.js`) needs equivalence AND package integrity, keeps the original immutable, never loses the last recoverable version and never lets an AI operation delete a version. No persistent adapter yet. |
| ADR-8 | Enforced at export for deletions only (E3): dangling connector / animation references need `approveReferences`. Otherwise not enforced. Every journal entry records the counts it uses (modified existing elements, slides, removed); aggregating them per AI operation group and asking for approval is not part of E2. |
