import {readAuthoredFormat} from "./features/authored-format-base";
import type { CellRange } from "@msheet/core/types";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget } from "./model/calculation-limits";
import type { Preparation } from "./internal/command-coordinator";
import { ownData, type Immutable } from "./internal/owned-data";
import { prepareRangeTargets } from "./features/range-targets";
import { prepareClearContent } from "./features/clear-content";
import { prepareClearCellMetadata } from "./features/clear-cell-metadata";
import { prepareBorderPreset } from "./features/border-preset";
import { prepareCellBorders } from "./features/cell-borders";
import { prepareConditionalFormatClear } from "./features/conditional-format-clear";
import { prepareDataValidationClear } from "./features/data-validation-clear";
import { checkCellCommandProtection } from "./features/cell-command-protection";
import { isCoordInBounds, normalizeBounds } from "@msheet/core/bounds";
import { readStoredCell, type CellChange } from "./internal/cell-store";
import type { AuthoredCell } from "./model/workbook";

/** Root composes metadata owners after any content preparation, without
 * publishing or recalculating an intermediate version. */
export function prepareClearRangeMetadata(state: Immutable<WorkbookState>, sheetId: string,
  ranges: readonly Immutable<CellRange>[], mode: "formatting" | "all", budget: CalculationBudget,
  registry?: FormulaFunctionRegistryReadView): Preparation<WorkbookState> & {readonly cellChanges?: readonly CellChange<AuthoredCell>[]} {
  const document = state.document, sheet = document.sheets[sheetId], grid = {rows: sheet.gridRows, cols: sheet.gridCols};
  const targets = prepareRangeTargets(ranges, grid, budget, sheet.merges);
  prepareClearContent(targets, state.calculation.cells[sheetId] ?? null, budget);
  for (const target of targets) for (const region of state.calculation.generated[sheetId]?.regions ?? []) {
    budget.charge("maxCellReads", 1);
    if (isCoordInBounds(normalizeBounds(region.range), target))
      return {status: "rejected", code: "pivotResultCell", message: "Use Pivot formatting to change generated result cells."};
  }
  if (sheet.protection && targets.length && !sheet.protection.permissions.formatCells)
    return {status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit clearing formats."};
  if (sheet.protection) for (const {row, col} of targets) {
    budget.charge("maxCellReads", 1);
    const format = readAuthoredFormat(sheet, row, col);
    if (format?.locked !== undefined || format?.hiddenFormula !== undefined)
      return {status: "rejected", code: "worksheetProtected", message: "Remove worksheet protection before clearing cell protection settings."};
  }
  if (mode === "all" && sheet.protection) {
    const writes = targets.flatMap(({row, col}) => {
      budget.charge("maxCellReads", 1);
      const cell = readStoredCell<AuthoredCell>(sheet.cells, row, col);
      if (!cell.present) return [];
      budget.charge("maxMaterializedCells", 1);
      return [{row, col, ...(cell.value.note === undefined ? {} : {note: null}),
        ...(cell.value.hyperlink === undefined ? {} : {hyperlink: null}),
        ...(cell.value.commentThread === undefined ? {} : {commentThread: null})}];
    });
    const rejected = checkCellCommandProtection(sheet.protection, sheet.cells, {kind: "cells.annotate", sheetId, writes}, budget, sheet);
    if (rejected) return rejected;
  }
  const currentConditional = sheet.conditionalFormats ?? [], currentValidation = sheet.dataValidationRules ?? [];
  const conditionalFormats = prepareConditionalFormatClear(currentConditional, ranges, grid, budget, registry);
  const dataValidationRules = mode === "all" ? prepareDataValidationClear(currentValidation, ranges, budget) : currentValidation;
  if (sheet.protection && (conditionalFormats !== currentConditional || dataValidationRules !== currentValidation))
    return {status: "rejected", code: "worksheetProtected", message: "Remove worksheet protection before changing range rules."};
  const cells = prepareClearCellMetadata(sheet, targets, mode, budget);
  const borders = prepareCellBorders(sheet.borderEdges, prepareBorderPreset(ranges, "none", {}, grid, sheet.merges, budget), state.identities.nextBorderOrder, budget);
  if (!cells.changes.length && borders.edges === sheet.borderEdges && conditionalFormats === currentConditional && dataValidationRules === currentValidation)
    return {status: "unchanged"};
  return {status: "prepared", cellChanges: cells.changes, state: ownData({...state, document: {...document, sheets: {...document.sheets, [sheetId]: {
    ...sheet, cells: cells.cells, borderEdges: borders.edges,
    ...(conditionalFormats === currentConditional ? {} : {conditionalFormats}),
    ...(dataValidationRules === currentValidation ? {} : {dataValidationRules}),
  }}}})};
}
