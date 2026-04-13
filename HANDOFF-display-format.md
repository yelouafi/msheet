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

The latest optimization pass:

- Added a combined engine display result: `{ text, color? }`
- Switched visible-cell UI callers to consume one combined display payload instead of selecting format sections twice
- Added a small rendered-cell memo in `src/ui/cell-display.ts`

This memo is keyed by:

- locale
- date-order preference
- decimal separator
- thousands separator
- `cell.input`
- `cell.format?.displayFormat`
- normalized value token

## Latest Benchmark Command

Run:

```bash
npm run bench:display-format
```

## Latest Benchmark Baseline

From the latest successful run:

- `formatCellDisplay general numeric`: about `3.07M ops/sec`
- `formatCellDisplay cached custom currency`: about `2.38M ops/sec`
- `formatCellDisplay cached custom fraction`: about `3.31M ops/sec`
- `formatCellDisplay cached custom date-time`: about `2.47M ops/sec`
- `formatCellDisplay combined text + color`: about `2.64M ops/sec`
- `formatCellValue + getCellDisplayColor via memoized wrappers`: about `1.42M ops/sec`
- `viewport-sized mixed formatting pass`: about `5,159 ops/sec`, mean about `0.194ms`
- `compileDisplayFormat unique patterns`: about `312k ops/sec`

## Verification Status

Last verified successfully with:

```bash
npm test
npm run build
npm run bench:display-format
```

## Most Likely Next Optimizations

### 1. Replace `JSON.stringify(...)` cache keys

Current hot code:

- `src/ui/cell-display.ts`

The UI display memo currently builds cache keys with `JSON.stringify(...)`. That is simple and correct, but it likely leaves performance on the table. A cheaper composite key strategy or nested `Map` structure is the next most promising improvement.

### 2. Avoid whole-cache clears

Current behavior:

- `DISPLAY_CACHE_LIMIT = 4096`
- full `displayCache.clear()` when the limit is reached

This creates periodic cliffs. Replace it with a tiny LRU or FIFO eviction scheme.

### 3. Add a cheap “visually empty” path for overflow blocking

Current hot path:

- `src/ui/SheetCanvas.tsx`
- `getOverflowTextClipRect`

That path still calls full formatting on neighbor cells only to decide whether overflow is blocked. A fast path here should help real scrolling/rendering work.

### 4. Reuse/collapse formatting work in measurement loops

Current hot paths:

- `src/ui/Grid.tsx` auto-fit
- `src/ui/Grid.tsx` row auto-expanded height recomputation

These still call `formatCellValue(...)` repeatedly while measuring text. They should reuse memoized display results or cache locally per pass.

### 5. Optimize fraction approximation

Current hot path:

- `src/engine/numeric.ts`
- `approximateFraction(...)`

This is still a bounded denominator scan. If fraction-heavy sheets become a hotspot, replacing it with a continued-fraction approximation would be a good next step.

## Suggested Next Session Plan

1. Add a benchmark for overflow blocking / neighbor scan work.
2. Replace the `JSON.stringify` cache key path in `src/ui/cell-display.ts`.
3. Replace full cache clears with bounded eviction.
4. Re-run `npm run bench:display-format` and compare against this handoff baseline.

## Files Most Relevant To Resume

- `src/engine/display-format-parser.ts`
- `src/engine/display-format-compiler.ts`
- `src/engine/display-format.ts`
- `src/engine/numeric.ts`
- `src/ui/cell-display.ts`
- `src/ui/CellRenderer.tsx`
- `src/ui/SheetCanvas.tsx`
- `src/engine/__benchmarks__/display-format.bench.ts`
- `src/engine/__tests__/display-format.test.ts`
- `src/ui/__tests__/cell-display.test.ts`

## Notes

- `tsconfig.tsbuildinfo` is currently modified because of successful builds.
- The repo instructions say engine behavior changes should be covered by headless tests in `src/engine/__tests__/`.
