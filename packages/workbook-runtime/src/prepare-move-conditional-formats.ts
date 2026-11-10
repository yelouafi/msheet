import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import type {CellCoord} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {WorkbookState, AuthoredConditionalFormatRule} from "./model/workbook";
import type {MoveFormulaNameScope} from "./model/move-formula-name-scope";
import type {CalculationBudget} from "./model/calculation-limits";
import {ownData, type Immutable} from "./internal/owned-data";
import {moveRangeRulePlacements, type MoveRulePlacement} from "./features/move-range-rule-placements";
import {moveConditionalFormatRules} from "./features/move-conditional-format-rules";
import {movePivotConditionalFormatRule} from "./features/move-pivot-conditional-format-rule";

type Rule = Immutable<AuthoredConditionalFormatRule>;
/** Prepare complete collections from the captured workbook. Destination growth
 * must already be reflected in its grid. Scoped owners bypass rectangle clipping
 * entirely, including rules with no current generated cells. */
export function prepareMoveConditionalFormats(state: Immutable<WorkbookState>,
  move: {readonly bounds: Immutable<RectBounds>; readonly start: Readonly<CellCoord>; readonly nameScope: MoveFormulaNameScope; readonly formulaBounds?: Immutable<RectBounds>; readonly sourceGeometry?: {readonly rows: number; readonly cols: number}},
  nextRule: number, budget: CalculationBudget, registry: FormulaFunctionRegistryReadView) {
  const sheets = state.document.sheetOrder.map(id => {
    budget.charge("maxCellReads", 1);
    const sheet = state.document.sheets[id];
    return {...sheet, rows: Math.max(sheet.gridRows, id === move.nameScope.sourceSheetId ? move.sourceGeometry?.rows ?? 0 : 0),
      cols: Math.max(sheet.gridCols, id === move.nameScope.sourceSheetId ? move.sourceGeometry?.cols ?? 0 : 0)};
  });
  const source = sheets.find(sheet => sheet.id === move.nameScope.sourceSheetId);
  const target = sheets.find(sheet => sheet.id === move.nameScope.targetSheetId);
  if (!source || !target) throw new TypeError("Missing conditional-format move worksheet.");
  const ordinary = new Map(sheets.map(sheet => [sheet.id, (sheet.conditionalFormats ?? []).filter(rule => !rule.scope)]));
  function* occupied() {
    for (const sheet of sheets) {
      for (const rule of sheet.conditionalFormats ?? []) yield rule.id;
      for (const rule of sheet.dataValidationRules ?? []) yield rule.id;
    }
  }
  const placed = moveRangeRulePlacements(ordinary.get(source.id)!, ordinary.get(target.id)!, {...source, rows: MAX_ROWS, cols: MAX_COLS}, {...target, rows: MAX_ROWS, cols: MAX_COLS},
    move.formulaBounds ?? move.bounds, move.start, nextRule, occupied(), budget);
  const placements: MoveRulePlacement<Rule>[] = [...placed.placements];
  for (const sheet of sheets) if (sheet.id !== source.id && sheet.id !== target.id) {
    for (const rule of ordinary.get(sheet.id)!) {
      budget.charge("maxMaterializedCells", 1);
      placements.push({rule, id: rule.id, sheetId: sheet.id, ranges: rule.ranges, kind: "retained"});
    }
  }
  const moved = moveConditionalFormatRules(placements, sheets, move, budget, registry);
  const collections = [];
  for (const sheet of sheets) {
    const rules = new Map(moved.find(collection => collection.sheetId === sheet.id)!.rules.map(rule => [rule.id, rule]));
    const retained: Rule[] = [];
    for (const original of sheet.conditionalFormats ?? []) {
      budget.charge("maxCellReads", 1);
      if (!original.scope) {
        const rule = rules.get(original.id);
        if (rule) {retained.push(rule); rules.delete(original.id);}
        continue;
      }
      const pivot = state.document.pivotTables[original.scope.pivotTableId];
      if (!pivot || pivot.sheetId !== sheet.id) throw new TypeError("Unsettled Pivot conditional-format move owner.");
      const result = state.calculation.pivots[pivot.id];
      const measures = (result?.definition ?? pivot.definition).measures;
      budget.charge("maxMaterializedCells", measures.length + 1);
      retained.push(movePivotConditionalFormatRule(original, {report: {id: pivot.id, sheetId: sheet.id, sheetName: sheet.name,
        anchor: pivot.anchor, measureIds: measures.map(measure => measure.id), cells: result?.layout.cells ?? []},
        grid: {rows: sheet.rows, cols: sheet.cols}}, {kind: "move", relocate: false,
        sourceRange: {start: (move.formulaBounds ?? move.bounds).topLeft, end: (move.formulaBounds ?? move.bounds).bottomRight}, targetStart: move.start, nameScope: move.nameScope}, budget, registry));
    }
    // Incoming source rules follow existing destination precedence. Preserve the
    // original order/priority representation on sheets receiving no new owners.
    const incoming = [...rules.values()];
    const compare = (a: Rule, b: Rule) => {budget.charge("maxDependencyEdges", 1); return a.priority - b.priority;};
    const final = incoming.length ? [...retained.sort(compare), ...incoming.sort(compare)]
      .map((rule, priority) => rule.priority === priority ? rule : ownData({...rule, priority})) : retained;
    budget.charge("maxMaterializedCells", final.length + 1);
    collections.push({sheetId: sheet.id, rules: final});
  }
  return ownData({collections, nextRule: placed.nextRule});
}
