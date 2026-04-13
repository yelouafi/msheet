# Display Format Handoff

## Goal

Continue performance and feature work on the custom `displayFormat` dialect used by the spreadsheet engine and UI.

## Current Status

We now have:

- A real display-format parser in `src/engine/display-format-parser.ts`
- A compiler/section selector in `src/engine/display-format-compiler.ts`
- A richer formatter in `src/engine/display-format.ts`
- Extended numeric-format support in `src/engine/numeric.ts`
- A display benchmark harness in `src/engine/__benchmarks__/display-format.bench.ts`
- A UI-layer combined display wrapper and memo in `src/ui/cell-display.ts`

The latest follow-up pass also added:

- A nested-map LRU-style display memo in `src/ui/cell-display.ts`
- A reusable overflow clip helper in `src/ui/overflow-clip.ts`
- A blank-neighbor fast path for overflow blocking
- Per-pass/per-view display resolvers for `SheetCanvas` and Grid measurement loops
- A cache-behavior regression test in `src/ui/__tests__/cell-display.test.ts`
- An overflow clip benchmark case in `src/engine/__benchmarks__/display-format.bench.ts`

## Implemented Features

The current dialect supports:

- Multi-section formats: positive / negative / zero / text
- Basic conditions like `[>100]`
- Basic colors like `[Red]`, `[Blue]`, `[Green]`
- Quoted literals
- Numeric placeholders
- Scientific notation
- Percent
- Currency-like prefixes and bracketed currency tokens like `[$€-407]`
- Date/time patterns like `yyyy-mm-dd`, `h:mm A/P`, `dddd, mmmm d, yyyy`
- Duration patterns like `[h]:mm:ss`
- Fraction formats like `# ?/?`, `# ??/??`, `# ?/8`, `?/?`
- Comma scaling like `0.0,`
- Spacing/fill token handling for `_` and `*`

## Performance Work Already Done

The latest optimization passes:

- Added a combined engine display result: `{ text, color? }`
- Switched visible-cell UI callers to consume one combined display payload instead of selecting format sections twice
- Added a small rendered-cell memo in `src/ui/cell-display.ts`
- Replaced JSON-stringified UI cache keys with a nested-map LRU path
- Replaced full-cache clears with bounded eviction
- Added a cheap blank-neighbor fast path in overflow clipping
- Reused display formatting work in `SheetCanvas` and Grid measurement flows

## Latest Benchmark Command

Run:

```bash
npm run bench:display-format
```

## Latest Benchmark Baseline

From the latest successful run on `2026-04-13`:

- `formatCellDisplay general numeric`: about `7.94M ops/sec`
- `formatCellDisplay cached custom currency`: about `7.61M ops/sec`
- `formatCellDisplay cached custom fraction`: about `7.37M ops/sec`
- `formatCellDisplay cached custom date-time`: about `8.42M ops/sec`
- `formatCellDisplay combined text + color`: about `6.85M ops/sec`
- `formatCellValue + getCellDisplayColor via memoized wrappers`: about `4.15M ops/sec`
- `viewport-sized mixed formatting pass`: about `9,851 ops/sec`, mean about `0.102ms`
- `overflow clip neighbor scan`: about `113.6k ops/sec`
- `compileDisplayFormat unique patterns`: about `305k ops/sec`

## Verification Status

Last verified successfully on `2026-04-13` with:

```bash
npm test
npm run build
npm run bench:display-format
```

## Most Likely Next Optimizations

### 1. Optimize fraction approximation

Current hot path:

- `src/engine/numeric.ts`
- `approximateFraction(...)`

This is still a bounded denominator scan. If fraction-heavy sheets become a hotspot, replacing it with a continued-fraction approximation would be a good next step.

### 2. Reduce `activeSheet*Key` JSON serialization churn in Grid

Current hot code:

- `src/ui/Grid.tsx`

The display-measurement paths now reuse display resolvers, but the Grid component still derives invalidation keys with `JSON.stringify(...)` over sheet cells, merges, and column widths. If auto-expanded rows or frequent edits show up in profiles, replacing those dependency keys with cheaper revision counters is the next obvious UI-side follow-up.

### 3. Add more canvas-focused benchmarks

Current benchmark coverage:

- `src/engine/__benchmarks__/display-format.bench.ts`

We now have an overflow clip scan benchmark, but there is still no benchmark for full visible-canvas cell building or wrapped-text measurement passes. If UI performance work continues, add benchmarks around:

- `buildCanvasCells(...)`
- row auto-expanded height recomputation
- column/row auto-fit scans

## Suggested Next Session Plan

1. Profile fraction-heavy formatting and decide whether `approximateFraction(...)` needs a continued-fraction rewrite.
2. Replace Grid’s `activeSheet*Key` JSON invalidation with cheaper revision counters or scoped stamps.
3. Add a benchmark for row-height recomputation and/or full canvas cell building.
4. Re-run `npm run bench:display-format` and compare against this handoff baseline.

## Files Most Relevant To Resume

- `src/engine/display-format-parser.ts`
- `src/engine/display-format-compiler.ts`
- `src/engine/display-format.ts`
- `src/engine/numeric.ts`
- `src/ui/cell-display.ts`
- `src/ui/CellRenderer.tsx`
- `src/ui/SheetCanvas.tsx`
- `src/ui/overflow-clip.ts`
- `src/ui/Grid.tsx`
- `src/engine/__benchmarks__/display-format.bench.ts`
- `src/engine/__tests__/display-format.test.ts`
- `src/ui/__tests__/cell-display.test.ts`

## Notes

- The repo instructions say engine behavior changes should be covered by headless tests in `src/engine/__tests__/`.
