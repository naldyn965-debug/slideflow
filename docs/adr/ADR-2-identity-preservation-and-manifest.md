# ADR-2: Preserve IDs; identity manifest

Status: Accepted (approved before E0; recorded in E0)

## Decision
- **Existing element IDs are preserved.** An operation never renumbers or reuses the ID of an element it did not create.
- A **manifest** records the identity of elements so that identity can be carried across a future PowerPoint export, edit in PowerPoint and re-import.
- Continuity is **best effort**: when PowerPoint or another tool rewrites IDs, the manifest is used to match elements again, and a match that cannot be made with confidence is reported, not guessed.

## Why
Patches (ADR-1), history, comments and AI references all point at elements by ID. If IDs change silently, those references break.

## Consequences
- Anything that creates elements must mint new IDs and never take an ID that is in use.
- Re-import must report elements it could not match instead of assigning them identities.
- E0 adds no manifest code and changes no ID logic (`scene.js` identity handling is untouched; only its import lines change).

## Open
The manifest's fields, where it is stored (inside the package or beside it), and the matching rules.
