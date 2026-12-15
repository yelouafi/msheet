import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import type {CellCoord} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {WorkbookState, AuthoredDataValidationRule} from "./model/workbook";
import type {MoveFormulaNameScope} from "./model/move-formula-name-scope";
import type {CalculationBudget} from "./model/calculation-limits";
import {ownData, type Immutable} from "./internal/owned-data";
import {moveRangeRulePlacements, type MoveRulePlacement} from "./features/move-range-rule-placements";
import {moveValidationRules} from "./features/move-validation-rules";
import {prepareMoveConditionalFormats} from "./prepare-move-conditional-formats";

/** Compose both rule families with one provisional identity cursor and budget.
 * The caller supplies settled grid dimensions, then publishes only the complete
 * result alongside the move's other workbook participants. */
export function prepareMoveRuleCollections(state: Immutable<WorkbookState>,
  move: {readonly bounds: Immutable<RectBounds>; readonly start: Readonly<CellCoord>; readonly nameScope: MoveFormulaNameScope; readonly formulaBounds?: Immutable<RectBounds>; readonly sourceGeometry?: {readonly rows: number; readonly cols: number}},
  budget: CalculationBudget, registry: FormulaFunctionRegistryReadView) {
  const formats = prepareMoveConditionalFormats(state, move, state.identities.nextRule, budget, registry);
  const sheets = state.document.sheetOrder.map(id => {
    budget.charge("maxCellReads", 1);
    const sheet = state.document.sheets[id];
    return {...sheet, rows: Math.max(sheet.gridRows, id === move.nameScope.sourceSheetId ? move.sourceGeometry?.rows ?? 0 : 0),
      cols: Math.max(sheet.gridCols, id === move.nameScope.sourceSheetId ? move.sourceGeometry?.cols ?? 0 : 0)};
  });
  const source = sheets.find(sheet => sheet.id === move.nameScope.sourceSheetId)!;
  const target = sheets.find(sheet => sheet.id === move.nameScope.targetSheetId)!;
  const rules = new Map(sheets.map(sheet => [sheet.id, sheet.dataValidationRules ?? []]));
  function* occupied() {
    for (const sheet of sheets) {
      for (const rule of sheet.dataValidationRules ?? []) yield rule.id;
      for (const rule of sheet.conditionalFormats ?? []) yield rule.id;
    }
    for (const collection of formats.collections) for (const rule of collection.rules) yield rule.id;
  }
  const placed = moveRangeRulePlacements(rules.get(source.id)!, rules.get(target.id)!, {...source, rows: MAX_ROWS, cols: MAX_COLS}, {...target, rows: MAX_ROWS, cols: MAX_COLS},
    move.formulaBounds ?? move.bounds, move.start, formats.nextRule, occupied(), budget);
  const placements: MoveRulePlacement<Immutable<AuthoredDataValidationRule>>[] = [...placed.placements];
  for (const sheet of sheets) if (sheet.id !== source.id && sheet.id !== target.id) {
    for (const rule of rules.get(sheet.id)!) {
      budget.charge("maxMaterializedCells", 1);
      placements.push({rule, id: rule.id, sheetId: sheet.id, ranges: rule.ranges, kind: "retained"});
    }
  }
  const validations = new Map(moveValidationRules(placements, sheets, move, budget, registry)
    .map(collection => [collection.sheetId, collection.rules]));
  budget.charge("maxMaterializedCells", sheets.length + 1);
  return ownData({nextRule: placed.nextRule, collections: formats.collections.map(collection => ({
    sheetId: collection.sheetId, conditionalFormats: collection.rules, dataValidationRules: validations.get(collection.sheetId)!,
  }))});
}
