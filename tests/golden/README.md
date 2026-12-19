# E0 golden reference

`ref/design.n6a.js` is `js/pptx/design.js` exactly as it was in the N6-A baseline (only the parser import path differs; the first line is a
comment). `tests/e0-foundation.mjs` runs the analysis of every deck in `tests/fixtures`, `tests/real` and (when `FOOD_PPTX` is set) the FOOD
deck through both this reference and the current `js/pptx/design.js`, and requires identical results (the `analyzedAt` timestamp excluded).
The comparison is made on one DOM, so it does not depend on which DOM implementation runs it. Do not edit the reference.
