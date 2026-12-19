# ADR-1: Commands and authoritative patches

Status: Accepted (approved before E0; recorded in E0)

## Decision
- An edit is stored as a **command** (its name and arguments) together with the **patch** it produced.
- **Only patches are replayed.** Command arguments are kept for display, audit and diagnosis; replay never re-runs a command.
- A patch contains the **before and after state** of what it changed and a **schema version**.
- The **order of added and deleted elements and of stacks** (z-order, layer stacks) is preserved by the patch.
- Replay is **deterministic**: the same patches applied to the same starting state give the same result, on every run.

## Why
Re-running a command can give a different result when the code or the data around it has changed (new defaults, new resolution rules).
Replaying recorded before/after states cannot drift. The schema version lets old patches be read after the format changes.

## Consequences
- Undo, redo, saved history and any future AI operation log all replay patches; none re-executes command code.
- A patch format change needs a new schema version and a reader for the old one.
- E0 does not change history or edit state (`history.js`, `edit-state.js` are protected). The N5 history stays as it is until the phase that implements this decision.

## Open (decided by the implementing phase, not here)
Field names and storage of patches; the schema version number; the migration rule between versions.
