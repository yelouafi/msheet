import {hasStoredCell} from "./internal/cell-store";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {readEffectiveAuthoredFormat} from "./features/authored-format-base";
import {readCandidateDomainCell} from "./features/candidate-cell";
import type {Immutable} from "./internal/owned-data";
import type {CalculationBudget} from "./model/calculation-limits";
import type {WorkbookState} from "./model/workbook";
import {readCellEditorInput} from "./read-cell-editor-input";

/** Editor reads share generated presentation over authored/axis formatting.
 * Reuse a caller's candidate cell without another read or format budget charge. */
export function readCandidateEditorInput(state: Immutable<WorkbookState>, sheetId: string, row: number, col: number,
  registry: FormulaFunctionRegistryReadView, budget: CalculationBudget, cell?: ReturnType<typeof readCandidateDomainCell>) {
  const sheet = state.document.sheets[sheetId];
  cell ??= readCandidateDomainCell({cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
    generated: state.calculation.generated[sheetId]}, row, col, budget);
  return readCellEditorInput(cell, state.document.settings, registry, budget, readEffectiveAuthoredFormat(sheet, row, col, cell),
    hasStoredCell(state.calculation.generated[sheetId]?.cells ?? null, row, col));
}
