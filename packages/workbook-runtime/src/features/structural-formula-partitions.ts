import { MAX_ROWS, MAX_COLS } from "@msheet/core/cell-address";
import { rewriteFormulaReferenceCoordinates } from "@msheet/formula-language";
import type { CellCoord } from "@msheet/core/types";
import type { AxisSplice } from "../internal/axis-splice";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Visit relative endpoints once for both structural and move partitions.
 * Coordinates may depend on the referenced sheet; domain and orientation cuts
 * apply even to references on sheets untouched by the edit. */
export function formulaEndpointCuts(formula: string, anchor: Readonly<CellCoord>, hostName: string,
  axis: "row" | "col", coordinates: readonly number[] | ((sheetName: string) => readonly number[]),
  start: number, end: number, budget: CalculationBudget, mixedCrossings = true) {
  const max = axis === "row" ? MAX_ROWS : MAX_COLS;
  if (axis !== "row" && axis !== "col" || ![start, end, anchor[axis]].every(n => Number.isSafeInteger(n) && n >= 0 && n < max)
    || start > end) throw new TypeError("Invalid formula partition interval.");
  const cuts = new Set<number>();
  const add = (value: number) => {
    if (!Number.isSafeInteger(value) || value < start || value > end + 1 || cuts.has(value)) return;
    budget.charge("maxMaterializedCells", 1); cuts.add(value);
  };
  add(start); add(end + 1);
  const absolute = axis === "row" ? "absRow" : "absCol";
  const endpoint = (point: Readonly<CellCoord>, flags: {readonly absRow: boolean; readonly absCol: boolean}, sheetName: string) => {
    if (flags[absolute]) return;
    const offset = point[axis] - anchor[axis];
    const critical = typeof coordinates === "function" ? coordinates(sheetName) : coordinates;
    for (const c of critical) add(c - offset);
    add(-offset); add(max - offset);
  };
  budget.charge("maxExpressionSteps", formula.length + hostName.length);
  rewriteFormulaReferenceCoordinates(formula, {hostSheetName: hostName, targetSheetName: null,
    visitMixedSheetEndpoint(point, flags) {
      budget.charge("maxDependencyEdges", 1);
      endpoint(point, flags, flags.sheetName);
    },
    mapRange(first, last, anchors) {
      budget.charge("maxDependencyEdges", 1);
      endpoint(first, anchors.start, anchors.sheetName);
      endpoint(last, anchors.end, anchors.sheetName);
      if (mixedCrossings && anchors.start[absolute] !== anchors.end[absolute]) {
        const fixed = anchors.start[absolute] ? first[axis] : last[axis];
        const relative = anchors.start[absolute] ? last[axis] : first[axis];
        const crossing = fixed - (relative - anchor[axis]);
        add(crossing); add(crossing + 1);
      }
      return {start: first, end: last};
    }});
  return ownData([...cuts].sort((a, b) => {budget.charge("maxDependencyEdges", 1); return a - b;}));
}

/** Candidate source-axis boundaries for compact formula bindings. */
export function partitionStructuralFormulaAxis(input: {
  readonly formula: string; readonly anchor: Readonly<CellCoord>;
  readonly host: {readonly id: string; readonly name: string};
  readonly referenceHost?: {readonly id: string; readonly name: string};
  readonly target: {readonly id: string; readonly name: string};
  readonly start: number; readonly end: number;
}, axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget, translationOnly = false) {
  const boundaries = splice.kind === "insert" ? [splice.index] : [splice.index, splice.index + splice.count];
  const max = axis === "row" ? MAX_ROWS : MAX_COLS;
  budget.charge("maxExpressionSteps", input.target.name.length);
  const cuts = formulaEndpointCuts(input.formula, input.anchor, (input.referenceHost ?? input.host).name, axis,
    sheet => translationOnly ? [] : [...(sheet.toUpperCase() === input.target.name.toUpperCase() ? boundaries : []),
      max - 1, ...(splice.kind === "insert" ? [max - splice.count] : [])], input.start, input.end, budget, !translationOnly);
  const result = new Set(cuts);
  if (!translationOnly && input.host.id === input.target.id) for (const c of boundaries)
    if (c >= input.start && c <= input.end + 1 && !result.has(c)) {budget.charge("maxMaterializedCells", 1); result.add(c);}
  return ownData([...result].sort((a, b) => {budget.charge("maxDependencyEdges", 1); return a - b;}));
}
