import {PackedCellCodec} from "./internal/packed-cell-codec";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {AuthoredCell, WorkbookState} from "./model/workbook";
import {ownData, type Immutable} from "./internal/owned-data";
import {CellEditor, readStoredCell} from "./internal/cell-store";
import {equalData} from "./internal/equal-data";
import type {CalculationBudget, CalculationLimits} from "./model/calculation-limits";
import type {PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import type {Preparation} from "./internal/command-coordinator";
import {prepareTableCellEditExpansions} from "./features/table-cell-edit-expansion";
import {planTableRowResizeCommand} from "./prepare-table-row-resize";
import {planTableColumnResizeCommand} from "./prepare-table-column-resize";
import {planAuthoredCellChanges} from "./prepare-authored-cell-changes";
import {planTableCellEdits} from "./prepare-table-cell-edits";

/** Settle table behavior after canonical range transfer. Preserve authored
 * records across follower growth; reparsing their displayed inputs loses types
 * and formatting carried by the transfer. */
export function* planTableRangeEdits(initial: Immutable<WorkbookState>, sheetId: string,
  coords: readonly {readonly row: number; readonly col: number}[], registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, now: Date, budget: CalculationBudget): PivotCalculationPlan<Preparation<WorkbookState>> {
  let state = initial;
  const sheet = state.document.sheets[sheetId], tables = Object.values(state.document.tables);
  budget.charge("maxMaterializedCells", tables.length);
  const expansion = prepareTableCellEditExpansions(sheet, tables, state.calculation.cells[sheetId] ?? null,
    state.calculation.generated[sheetId], coords, budget);
  for (const command of expansion) {
    const result = command.kind === "table.resizeRows"
      ? yield* planTableRowResizeCommand(state, command, registry, limits, now, budget)
      : command.kind === "table.resizeColumns"
        ? yield* planTableColumnResizeCommand(state, command, registry, limits, now, budget)
        : undefined;
    if (result?.status === "rejected") return result;
    if (result?.status === "prepared") state = ownData(result.state);
  }
  if (expansion.some(command => command.kind === "table.resizeRows")) {
    const current = state.document.sheets[sheetId], editor = new CellEditor<AuthoredCell>(current.cells, new PackedCellCodec<AuthoredCell>());
    for (const coord of coords) {
      budget.charge("maxCellReads", 2);
      const original = readStoredCell<AuthoredCell>(sheet.cells, coord.row, coord.col), grown = editor.read(coord.row, coord.col);
      if (equalData(original, grown)) continue;
      budget.charge("maxMaterializedCells", 1);
      if (original.present) editor.set(coord.row, coord.col, original.value);
      else editor.delete(coord.row, coord.col);
    }
    const restored = editor.finish();
    if (restored.changes.length) {
      const result = yield* planAuthoredCellChanges(state, sheetId, {...restored,
        requiredRows: current.gridRows, requiredCols: current.gridCols}, registry, limits, now, budget);
      if (result.status === "rejected") return result;
      if (result.status === "prepared") state = ownData(result.state);
    }
  }
  const inferred = yield* planTableCellEdits(state, sheetId, coords, registry, limits, now, budget);
  if (inferred.status !== "unchanged") return inferred;
  return state === initial ? {status: "unchanged"} : {status: "prepared", state};
}
