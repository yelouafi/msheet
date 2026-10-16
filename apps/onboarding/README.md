# Formula evaluation explorable

A static, scroll-driven visual explainer of how `packages/workbook-runtime`
evaluates formulas: the pipeline (compile, dirty, order, evaluate, reconcile,
publish), the generic vs packed paths, packed keys, compact cell storage,
expansion and the read index.

Open `apps/onboarding/index.html` by double-clicking it (works from `file://`).
No build, no `package.json`, no network.

`guide.html` is a companion written guide (teaching-style chapters, code excerpts with file:line, a "Changing this safely" note and tests per chapter). It links to the explorable scenes and back.

Files: `guide.html`, `guide.css`, `guide.js` (guide page and its figures), `index.html` (scenes and captions), `style.css`, `common.js` (grid view
and event player), `scenes-a.js` (pipeline scenes), `scenes-b.js` (path race,
keys, storage, expansion, interval tree, code map), `app.js` (boot and pipeline
bar), `sim.js` (a small teaching model of the algorithm's shape, not the real
engine; its counts are illustrative).

Maintenance: the guide quotes real code with file:line; re-check the excerpts and line numbers when those files change. Each scene has a "Where this lives in the code" drawer with real
files and symbols. Update the page when the evaluation design changes
(`features/calculation.ts`, `features/formula-order.ts`, `internal/*`,
`core/cell-address.ts`).
