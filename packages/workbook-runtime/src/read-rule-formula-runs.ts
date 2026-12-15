import type {CellCoord, SelectionRange} from "@msheet/core/types";
import {formulaEndpointCuts} from "./features/structural-formula-partitions";
import {getStructuredReferenceOccurrences, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {WorkbookState} from "./model/workbook";
import type {StructuralFormulaBinding} from "./model/rule-formula-binding";
import {CalculationLimitError, type CalculationBudget} from "./model/calculation-limits";
import {ownData, type Immutable} from "./internal/owned-data";
import {unionRuleRanges} from "./internal/row-range-permutation";
import {readStructuralFormulaBinding} from "./features/structural-formula-bindings";
import {requireFiniteRuleEnumeration} from "./features/rule-enumeration-limit";
import {prepareTableRangeReferences} from "./features/table-range-references";

export interface WorkbookRuleFormulaRunsQuery {
  readonly sheetId: string;
  readonly ruleId: string;
  readonly family: "conditionalFormat" | "validation";
  readonly maxRuns: number;
}
export interface WorkbookRuleFormulaRun {
  readonly range: Immutable<SelectionRange>;
  readonly formulas: readonly {readonly formula: string; readonly input: string}[];
}

/** Disjoint worksheet-space runs. Each input translates from the run's start
 * to every covered caller; exact historical programs are expanded only finitely. */
export function readRuleFormulaRuns(state: Immutable<WorkbookState>, query: WorkbookRuleFormulaRunsQuery,
  registry: FormulaFunctionRegistryReadView, budget: CalculationBudget) {
  if (!Number.isSafeInteger(query.maxRuns) || query.maxRuns < 1) throw new TypeError("Invalid rule run limit.");
  if (query.family !== "conditionalFormat" && query.family !== "validation") throw new TypeError("Invalid rule family.");
  const sheet = Object.hasOwn(state.document.sheets, query.sheetId) ? state.document.sheets[query.sheetId] : undefined;
  if (!sheet) throw new RangeError("Unknown worksheet.");
  const rules = query.family === "conditionalFormat" ? sheet.conditionalFormats : sheet.dataValidationRules;
  budget.charge("maxCellReads", rules?.length ?? 0);
  const rule = rules?.find(candidate => candidate.id === query.ruleId);
  if (!rule) throw new RangeError("Unknown rule.");
  const slots = rule.formulaBindings;
  if (!slots?.length) return null;
  type Tile = {range: Immutable<SelectionRange>; bindings: Immutable<StructuralFormulaBinding>[]};
  let tiles: Tile[] = slots[0].bindings.map(binding => {
    budget.charge("maxMaterializedCells", 1);
    return {range: binding.range, bindings: [binding]};
  });
  for (const slot of slots.slice(1)) {
    const overlay: Tile[] = [];
    for (const tile of tiles) for (const b of slot.bindings) {
      budget.charge("maxDependencyEdges", 1);
      const start = {row: Math.max(tile.range.start.row, b.range.start.row), col: Math.max(tile.range.start.col, b.range.start.col)};
      const end = {row: Math.min(tile.range.end.row, b.range.end.row), col: Math.min(tile.range.end.col, b.range.end.col)};
      if (start.row > end.row || start.col > end.col) continue;
      budget.charge("maxMaterializedCells", 1);
      overlay.push({range: {start, end}, bindings: [...tile.bindings, b]});
    }
    tiles = overlay;
  }
  // An updated operand can retain an anchor outside its coverage. Translating
  // first to an invalid edge would erase references recoverable farther inside.
  // Partition its translation domain before choosing any run input.
  const partitioned: Tile[] = [];
  for (const tile of tiles) {
    const cuts = (axis: "row" | "col") => {
      const values = new Set([tile.range.start[axis], tile.range.end[axis] + 1]);
      for (const b of tile.bindings) if (!b.transforms.length
        && (b.basis.anchor.row !== b.range.start.row || b.basis.anchor.col !== b.range.start.col)) {
        for (const cut of formulaEndpointCuts(b.basis.formula, b.basis.anchor,
          (b.basis.referenceHost ?? b.basis.host).name, axis, [], tile.range.start[axis], tile.range.end[axis], budget, false)) values.add(cut);
      }
      return [...values].sort((a, b) => {budget.charge("maxDependencyEdges", 1); return a - b;});
    };
    const rows = cuts("row"), cols = cuts("col");
    for (let r = 0; r < rows.length - 1; r++) for (let c = 0; c < cols.length - 1; c++) {
      budget.charge("maxMaterializedCells", 1);
      partitioned.push({range: {start: {row: rows[r], col: cols[c]}, end: {row: rows[r + 1] - 1, col: cols[c + 1] - 1}}, bindings: tile.bindings});
    }
  }
  const classified = partitioned.map(tile => {
    const inputs = tile.bindings.map(b => readStructuralFormulaBinding(b, tile.range.start, budget, registry));
    const expand = tile.bindings.some(b => b.transforms.length > 0) || inputs.some(input => {
      budget.charge("maxExpressionSteps", input.length);
      return getStructuredReferenceOccurrences(input).length > 0;
    });
    return {...tile, inputs, expand};
  });
  // Union first: structural cuts must not disguise a whole program as many
  // individually finite rectangles. Refuse before visiting its caller cells.
  for (const range of unionRuleRanges(classified.filter(t => t.expand).map(t => t.range), budget)) requireFiniteRuleEnumeration(range);
  const runs: WorkbookRuleFormulaRun[] = [];
  let count = 0;
  for (const tile of classified) {
    count += tile.expand ? (tile.range.end.row - tile.range.start.row + 1) * (tile.range.end.col - tile.range.start.col + 1) : 1;
    if (!Number.isSafeInteger(count) || count > query.maxRuns) throw new CalculationLimitError("maxMaterializedCells");
  }
  budget.charge("maxMaterializedCells", count * (slots.length + 1));
  const formulasAt = (tile: typeof classified[number], cell: Immutable<CellCoord>, expand: boolean) => tile.bindings.map((b, i) => {
    let input = expand ? readStructuralFormulaBinding(b, cell, budget, registry) : tile.inputs[i];
    if (expand) for (const table of Object.values(state.document.tables)) {
      budget.charge("maxCellReads", 1);
      const includeImplicit = table.sheetId === query.sheetId && cell.row >= table.range.start.row && cell.row <= table.range.end.row
        && cell.col >= table.range.start.col && cell.col <= table.range.end.col;
      budget.charge("maxExpressionSteps", input.length);
      input = prepareTableRangeReferences(input, table, state.document.sheets[table.sheetId].name,
        {sheetId: query.sheetId, cell, includeImplicit}, budget);
    }
    return {formula: slots[i].formula, input};
  });
  for (const tile of classified) {
    if (!tile.expand) runs.push({range: tile.range, formulas: formulasAt(tile, tile.range.start, false)});
    else for (let row = tile.range.start.row; row <= tile.range.end.row; row++) for (let col = tile.range.start.col; col <= tile.range.end.col; col++) {
      budget.charge("maxCellReads", 1);
      const cell = {row, col};
      runs.push({range: {start: cell, end: cell}, formulas: formulasAt(tile, cell, true)});
    }
  }
  runs.sort((a, b) => {budget.charge("maxDependencyEdges", 1); return a.range.start.row - b.range.start.row || a.range.start.col - b.range.start.col;});
  return ownData(runs);
}
