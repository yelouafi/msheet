import { MAX_ROWS, MAX_COLS } from "@msheet/core/cell-address";
import { rewriteFormulaReferenceCoordinates } from "@msheet/formula-language";
import type { CellCoord } from "@msheet/core/types";
import type { AxisSplice } from "../internal/axis-splice";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Candidate source-axis boundaries for compact formula bindings. Work depends
 * on reference count, not covered cells. These cuts are not independent rules:
 * population, priority and identity remain with the original semantic owner. */
export function partitionStructuralFormulaAxis(input: {
  readonly formula: string; readonly anchor: Readonly<CellCoord>;
  readonly host: {readonly id: string; readonly name: string};
  readonly referenceHost?: {readonly id: string; readonly name: string};
  readonly target: {readonly id: string; readonly name: string};
  readonly start: number; readonly end: number;
}, axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget, translationOnly = false) {
  if (axis !== "row" && axis !== "col" || ![input.start, input.end, input.anchor[axis]].every(n => Number.isSafeInteger(n) && n >= 0 && n < (axis === "row" ? MAX_ROWS : MAX_COLS))
    || input.start > input.end) throw new TypeError("Invalid formula partition interval.");
  const cuts = new Set<number>();
  const add = (value: number) => {
    if (!Number.isSafeInteger(value) || value < input.start || value > input.end + 1 || cuts.has(value)) return;
    budget.charge("maxMaterializedCells", 1); cuts.add(value);
  };
  add(input.start); add(input.end + 1);
  const boundaries = splice.kind === "insert" ? [splice.index] : [splice.index, splice.index + splice.count];
  if (!translationOnly && input.host.id === input.target.id) for (const boundary of boundaries) add(boundary);
  budget.charge("maxExpressionSteps", input.formula.length + (input.referenceHost ?? input.host).name.length + input.target.name.length);
  rewriteFormulaReferenceCoordinates(input.formula, {hostSheetName: (input.referenceHost ?? input.host).name, targetSheetName: null,
    mapRange(start, end, anchors) {
      budget.charge("maxDependencyEdges", 1);
      const absolute = axis === "row" ? "absRow" : "absCol";
      for (const [point, flags] of [[start, anchors.start], [end, anchors.end]] as const) {
        if (flags[absolute]) continue;
        const offset = point[axis] - input.anchor[axis];
        if (!translationOnly && anchors.sheetName.toUpperCase() === input.target.name.toUpperCase())
          for (const boundary of boundaries) add(boundary - offset);
        // Translation can invalidate a relative reference at the coordinate
        // domain's edges even when the structural splice is far away.
        const max = axis === "row" ? MAX_ROWS : MAX_COLS;
        add(-offset); add(max - offset);
        if (!translationOnly) {
          // A point at the final coordinate is not an edge-pinned range.
          add(max - 1 - offset);
          if (splice.kind === "insert") add(max - splice.count - offset);
        }
      }
      if (!translationOnly && anchors.start[absolute] !== anchors.end[absolute]) {
        const fixed = anchors.start[absolute] ? start[axis] : end[axis];
        const relative = anchors.start[absolute] ? end[axis] : start[axis];
        const crossing = fixed - (relative - input.anchor[axis]);
        add(crossing); add(crossing + 1);
      }
      return {start, end};
    }});
  return ownData([...cuts].sort((a, b) => {budget.charge("maxDependencyEdges", 1); return a - b;}));
}
