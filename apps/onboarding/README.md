# Formula evaluation explorable

A static, scroll-driven visual explainer of how `packages/workbook-runtime`
evaluates formulas: the pipeline (compile, dirty, order, evaluate, reconcile,
publish), the generic vs packed paths, packed keys, compact cell storage,
expansion and the read index.

Open `apps/onboarding/index.html` by double-clicking it (works from `file://`).
No build, no `package.json`, no network.

Files: `index.html` (scenes and captions), `style.css`, `common.js` (grid view
and event player), `scenes-a.js` (pipeline scenes), `scenes-b.js` (path race,
keys, storage, expansion, interval tree, code map), `app.js` (boot and pipeline
bar), `sim.js` (a small teaching model of the algorithm's shape, not the real
engine; its counts are illustrative).

Maintenance: each scene has a "Where this lives in the code" drawer with real
files and symbols. Update the page when the evaluation design changes
(`features/calculation.ts`, `features/formula-order.ts`, `internal/*`,
`core/cell-address.ts`).
