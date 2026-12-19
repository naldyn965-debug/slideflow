# Phase E3: Writer and validation

Writes the committed edits (E1 Effective Document State, E2 authoritative records) into a **new .pptx**, validates the result, and keeps the
original and the last recoverable version safe (ADR-1, ADR-3). No UI change, no storage, no E4 work.

**Inputs that were available:** the E2 project (the ZIP, its report and its verification runner), the accepted ADRs (1, 2, 3, 8) and the E1 / E2
phase documents. **Not available:** the E3 Work Order, the roadmap and an E3 file boundary. The boundary used is the E2 one, narrowed to what a
writer needs (`tools/e3-boundary-check.mjs`); the decisions it forced are under "Decisions to confirm".

## What was built

| File | What it is |
|---|---|
| `js/export/xml.js` | `parseXml` / `serializeXml` (a part keeps its own XML declaration, BOM and the line break after it), `canon` (canonical form of a node: namespace + local name, sorted attributes, no namespace declarations, text as it is; used to *prove* an element is unchanged), `hasIllegalXmlChar`. |
| `js/export/ops.js` | The DOM operations the writer may perform, each changing one thing of one node: `setXfrm`, `applyTextEdits`, `applyTextStyle`, `applyFill`, `applyLine`, `removeNode`, `insertShapes`, `reorderChildren`, `dropConnections`. Failures throw `ExportError` with a `code`. |
| `js/export/package.js` | `assemble` (a new archive: every entry of the original in the same order, with name, date and comment; replaced entries get new bytes, every other entry exactly its bytes; creates no entry), `sha256`, `relsPartOf`, `resolveTarget`. |
| `js/export/writer.js` | `writePptx(parsed, edits?, opts?)`. |
| `js/export/validate.js` | `validateExport` (nine named checks) and `compareEffective` (the effective-scene comparison). |
| `js/export/safe.js` | `createVersionStore`, `createMemoryAdapter`, `exportSafely`: original, promotion, failure behaviour. |
| `tests/e3-writer.mjs`, `tests/e3-core.mjs` | 359 checks (114 without a browser). |
| `tools/e3-boundary-check.mjs`, `e3-make-manifest.mjs`, `e3-e2-manifest.json` | The file-boundary gate and its manifest (sha256 of the 271 files of the E2 tree). |
| `tools/e3-mutations.mjs`, `tools/e3-verify.mjs` | Mutation run (85 mutants) and the one-command verification. |

No existing source file changed. Outside the new files: `package.json` (four scripts), three marked `// E3` lines in `tools/e2-boundary-check.mjs`
(it passes the E3 gate's file lists on to the earlier gates, as E2 did for E1), and documentation.

## How a write works

```
writePptx(parsed, edits, opts) -> { ok, bytes, size, sha256, identical, parts: {changed, unchanged, total}, slides, findings, referenceReport, validation, equivalence }
```

1. **Plan.** Records of the edit-state (`moves, resizes, rotations, texts, styles, added, deleted, stacks`) say which slide parts are touched. A record with
   no slide part, or for a part that is not a slide of the deck, stops the write.
2. **Per touched slide**, on a *fresh* parse of the part's bytes (the document the scene reads is never touched):
   - every element of the scene is found in the copy by its path and **proved** to be the scene's own XML (`canon` equality); a package that changed
     under the writer is refused (`map-mismatch`);
   - records are checked against the file (`stale-record`: a move made for another position, a text edit made for other text);
   - deletions that leave connectors or animations pointing at the element need `approveReferences` (ADR-8, below);
   - content edits are written on the nodes found first, then deletions, then the elements made in the preview (appended before a trailing
     `extLst`), then stacking orders (permuting the level's children; the level's properties stay where they were);
   - copies of original elements bring their relationships: each new relationship is a clone of the source `<Relationship>` with the new `Id`
     (same `Type`, same `Target`: the media part is shared, never duplicated);
   - **proof that nothing but the records changed**: everything outside the shape tree is canonically identical, the tree's own properties are, the number
     of elements adds up, and every surviving element is canonically identical to the file's apart from the parts its record names (a moved element:
     everything but its transform; a text edit: everything but `<a:t>`; and so on). A stray attribute written by an op fails here.
   - the part is serialised, parsed again and compared with what was built.
3. **Assemble** a new archive (`package.js`). Nothing is created in the package: no new part, no new media, `[Content_Types].xml` untouched.
4. **Validate** (`validate.js`), and only then hand out the bytes.

Nothing partial is ever produced: one refusal on one slide gives no package at all.

### What each edit writes

| Record | Written |
|---|---|
| move | `<a:off>` only (the size, angle and mirroring keep the spelling the file has) |
| resize | `<a:ext>` and `<a:off>` |
| rotation / flip | `rot` (60000ths, 0..21599999; removed at 0), `flipH`, `flipV` |
| element that inherits its place (placeholder) | a complete own `<a:xfrm>`, first in `spPr` |
| table / chart / other graphic frame | its `<p:xfrm>` |
| text | the `<a:t>` of the edited run (a run holding several script segments: the segments joined); typed into an empty paragraph: one `<a:r>` with a copy of `<a:endParaRPr>` |
| text style | size, bold, italic, colour, font (`latin`, `ea`, `cs`) on every run and on `<a:endParaRPr>` of an empty paragraph, children in schema order; **a hyperlink run keeps its colour** |
| fill / outline colour | one solid fill replacing the old one, in schema order; the outline's own fill replaced, width / dash / joins kept |
| delete | the node (descendants go with it); connections of kept connectors that named it are dropped (what PowerPoint does) |
| added text box / shape / icon | the same XML the preview builds (`addedElement`) |
| copy of an original element | its XML with its new ids and relationships |
| stacking order | the order of the level's children |

## Validation

`validateExport` runs, in this order (each is a named line of the report):

`archive-opens`, `same-entries` (same entries, same order, folders included), `content-types-unchanged`, `unchanged-bytes` (every entry that was not
rewritten has exactly the bytes of the original, SHA-256), `changed-parts-expected` (the parts that differ are exactly the planned ones), `xml-wellformed`,
`relationships` (unique ids, every internal target exists, no new dangling `r:id` / `r:embed` / `r:link`), `shape-ids` (no id twice that was not twice before),
`effective-equivalence`.

**Effective-scene equivalence (ADR-3).** The exported file is read back with the project's own parser and its effective scene is compared with the effective
scene of the edits, element by element: kind, tag, name, hidden, geometry, placeholder, frame and box (within the rounding of EMU: 1.5 and 30 EMU), style,
text (paragraph text and the run properties character by character, so the split into script segments does not matter), parent, children, support level, the
stacking order of every slide and the element counts. Elements are matched by id; an id the file itself makes unstable (a repeated id, or no id) is matched by
fingerprint (ADR-2).

**Explained differences** (never hidden; listed as `info` findings and in `equivalence.explained`):

- *script-font*: edited text is drawn in the run's own font by the preview; a reader splits it into script segments and gives each script its own font. Only a
  font difference, only on an element whose text was edited.
- *colour-note*: the note "text colour transform ... is not applied" belongs to the colour the file gives a run: a colour edit removes it, and the preview
  never records it for text typed into an empty paragraph. Only that note, only on an element whose text or style was edited.
- the "repeated id" support note moves with the order of two elements that share an id, not with their content, and is not compared.

Anything else is a difference and blocks the export.

## Safe failure (`safe.js`)

- The original is stored once under a key that is never written twice or deleted; another file is refused as the original.
- A version is promoted only when `equivalent` and `intact` are both true (`exportSafely` derives them from the validation; with `verify: false` the
  equivalence is unknown and nothing is promoted).
- A promotion stores the bytes, reads them back and compares the digest, then replaces the **index in one write**. A failure at any step (store, read-back,
  index) leaves the store exactly as it was; tested with adapters that fail at each step and one that returns other bytes than it was given.
- The newest `keep` (>= 2) baselines are kept, the original always. An AI operation can never delete a version; nobody can delete the original or the last
  recoverable one.
- Calls to a store run one at a time, in order.

## Decisions to confirm

1. **Boundary.** There was no E3 Work Order; the boundary is the E2 one, narrowed (see the gate). The E2 gate has three lines marked `// E3`.
2. **ADR-8 at export.** A deletion needs `approveReferences: true` when a connector end or an animation names the deleted element (and the name is not shared
   with another element). Approved: connections of kept connectors are dropped; animation nodes are left exactly as the file has them and a warning says
   so. Orphaned relationships alone need no approval (they are kept in the package and reported as info). ADR-8 says "a non-empty referenceReport"; this
   reads it as the dangling references, not the unused relationships.
3. **Alternate content.** An edit inside `mc:AlternateContent` is written to the branch that is drawn; the other branch stays as the file has it; a warning
   names the element.
4. **Carriage returns.** Text with a carriage return is refused (XML parsers turn it into a line feed, so it would not read back as written).
5. **Fonts.** A font edit is written to `latin`, `ea` and `cs`, so Arabic text takes it too.
6. **Nothing is wired.** No UI, no storage adapter (interface and memory adapter only), no export button: that belongs to a later phase.

## Tests and what they prove

`node tests/e3-writer.mjs` (359 checks; `SF_NOBROWSER=1`: 114; `FOOD_PPTX=...` adds the FOOD deck to the random edits; `E3_SEEDS=n`, default 3).

- **A** numbers, text, package assembly (no DOM, the app's own `vendor/jszip`). **B** the version store with adapters that fail at every step. **C** static guards
  (import lists, no storage / network / DOM, nothing outside `js/export` imports the writer). **D** the E3 gate and its 19 self-tests. **E** real decks in
  Chromium (244 checks): no edits give the same package entry for entry; every edit kind with XML-level assertions (exact `off` / `ext` numbers, schema order,
  hyperlink colour, empty paragraphs, multi-script runs, group children, inherited placeholders, tables and charts, deletions with and without approval,
  animations, connectors, copies with relationships, layers); unsupported content (chart, diagram, OLE, alternate content, unknown tags) canonically identical;
  every refusal (stale records, unknown elements, control characters, carriage returns, a package that changed under the writer); damaged packages the
  validator must find (lost entry, flipped byte, broken XML, dangling `r:id`, repeated id, wrong position, wrong text, changed content types, not a ZIP);
  `compareEffective` in both directions; undo, redo and replay export **byte-identical** files; a second-generation edit; the identity manifest matches the
  exported file element for element; the safe store with real exports; and seeded random edits on every fixture deck (159 of 159 exports valid and equivalent
  with 3 seeds; 636 of 636 with 12 seeds, 8166 commands).
- **Mutation run** (`node tools/e3-mutations.mjs`, ~30 min on one core, one random seed per deck): 85 mutants, 79 killed, 0 survived, 6 documented equivalent.
  Equivalent: the five internal proofs of the writer cannot be made to fail by valid input (their tests are mutants 81 to 85, which break an op invisibly and are
  killed *by those proofs*), and the explicit protection of the newest versions in `safe.js` is redundant with the pruning slice for `keep >= 2`.

## Limits (not claimed)

- **Not opened in PowerPoint, Keynote or LibreOffice.** "Valid" means: the package is intact, XML is well formed, relationships resolve, and the project's own parser reads
  back exactly what the edits say. PowerPoint's own repair behaviour was not tested.
- Animation timing referring to a deleted shape is left as the file has it (PowerPoint may repair or ignore it: not tested).
- Mixed-script runs: the preview and a reader may split edited text differently (explained difference above); a font edit and a text edit on the same element
  are compared without the font.
- Elements that are not drawn (the other branch of alternate content) are never edited.
- The FOOD deck and the jsdom-dependent parts of the earlier suites were not run in the environment this was built in (see the report).
