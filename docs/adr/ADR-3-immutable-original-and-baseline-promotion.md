# ADR-3: Immutable original; baseline promotion

Status: Accepted (approved before E0; recorded in E0)

## Decision
- The **original** uploaded file is immutable. It is never modified, overwritten or deleted by an edit.
- A new **baseline** may be promoted only when (1) the **effective scene is equivalent** to the one it replaces, as the editor sees it after all patches, and (2) the **package is intact**.
- **Unsupported OOXML and relationships are preserved**: parts and relationships the editor does not understand are carried through unchanged.
- **Any unexplained difference blocks promotion.**
- **AI cannot delete versions.** The original and the **last recoverable version** are protected from deletion.

## Why
A deck the editor cannot fully read still belongs to the user. Promotion must never lose content the editor did not understand, and there must always be a version to go back to.

## Consequences
- Export and re-import must carry unknown parts and relationships through; promotion compares effective scenes and checks package integrity before it replaces a baseline.
- A promotion that fails either check stops with the differences listed.
- Version deletion by an AI operation is not a permitted operation at all (not "needs approval").
- E0 changes no storage and no export code; there is no export yet.

## Open
How "effective-scene equivalence" is computed, the integrity checks, and how many recoverable versions are kept.
