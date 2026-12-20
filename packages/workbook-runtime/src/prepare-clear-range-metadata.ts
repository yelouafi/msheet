import {prepareTableTotalOverrides} from "./features/table-total-overrides";
import {WHOLE_AXIS_END} from "@msheet/core/cell-address";
import {prepareNameGridGrowth} from "./features/name-grid-growth";
import {prepareClearAxisFormats} from "./features/clear-axis-formats";
import type {WholeAxisRanges} from "./features/whole-axis-ranges";
import {readAuthoredFormat} from "./features/authored-format-base";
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
import { doBoundsIntersect, normalizeBounds } from "@msheet/core/bounds";
import { readStoredCell, type CellChange } from "./internal/cell-store";
import type { AuthoredCell } from "./model/workbook";

/** Root composes metadata owners after any content preparation, without
 * publishing or recalculating an intermediate version. */
export function prepareClearRangeMetadata(state: Immutable<WorkbookState>, sheetId: string,
  resolved: WholeAxisRanges, mode: "formatting" | "all", budget: CalculationBudget,
  registry?: FormulaFunctionRegistryReadView): Preparation<WorkbookState> & {readonly cellChanges?: readonly CellChange<AuthoredCell>[]} {
  const document = state.document, sheet = document.sheets[sheetId], grid = {rows: sheet.gridRows, cols: sheet.gridCols};
  const {cellRanges: ranges, wholeRows, wholeColumns, wholeSheet} = resolved;
  for (const region of state.calculation.generated[sheetId]?.regions ?? []) {
    budget.charge("maxExpressionSteps", 1);
    const {topLeft, bottomRight} = normalizeBounds(region.range);
    const intersects = (intervals: typeof wholeRows, start: number, end: number) => intervals.some(interval => {
      budget.charge("maxExpressionSteps", 1); return interval.start <= end && interval.end >= start;
    });
    if (wholeSheet || intersects(wholeRows, topLeft.row, bottomRight.row) || intersects(wholeColumns, topLeft.col, bottomRight.col)
      || ranges.some(range => {
        budget.charge("maxExpressionSteps", 1);
        return doBoundsIntersect({topLeft, bottomRight}, normalizeBounds(range));
      }))
      return {status: "rejected", code: "pivotResultCell", message: "Use Pivot formatting to change generated result cells."};
  }
  const axes = prepareClearAxisFormats(sheet, resolved, grid, budget);
  const {rowFormats: _rows, columnFormats: _columns, ...baseSheet} = sheet;
  const postSheet = {...baseSheet, ...(axes.rowFormats ? {rowFormats: axes.rowFormats} : {}),
    ...(axes.columnFormats ? {columnFormats: axes.columnFormats} : {})};
  const targets = prepareRangeTargets(ranges, grid, budget, sheet.merges);
  const settlement = [...targets, ...axes.outsideGrid];
  prepareClearContent(targets, state.calculation.cells[sheetId] ?? null, budget);
  if (sheet.protection && (targets.length || wholeSheet || wholeRows.length || wholeColumns.length) && !sheet.protection.permissions.formatCells)
    return {status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit clearing formats."};
  if (sheet.protection && axes.removesProtection)
    return {status: "rejected", code: "worksheetProtected", message: "Remove worksheet protection before clearing cell protection settings."};
  if (sheet.protection) for (const {row, col} of settlement) {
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
  const ruleRanges = [
    ...resolved.partialRanges,
    ...wholeColumns.map(({start, end}) => ({start: {row: 0, col: start}, end: {row: WHOLE_AXIS_END.row, col: end}})),
    ...wholeRows.map(({start, end}) => ({start: {row: start, col: 0}, end: {row: end, col: WHOLE_AXIS_END.col}})),
    ...(wholeSheet ? [{start: {row: 0, col: 0}, end: WHOLE_AXIS_END}] : []),
  ];
  const conditionalFormats = prepareConditionalFormatClear(currentConditional, ruleRanges, budget, registry);
  const dataValidationRules = mode === "all" ? prepareDataValidationClear(currentValidation, ruleRanges, budget) : currentValidation;
  if (sheet.protection && (conditionalFormats !== currentConditional || dataValidationRules !== currentValidation))
    return {status: "rejected", code: "worksheetProtected", message: "Remove worksheet protection before changing range rules."};
  const cells = prepareClearCellMetadata(postSheet, settlement, mode, budget);
  const borders = prepareCellBorders(sheet.borderEdges, prepareBorderPreset(ranges, "none", {}, grid, sheet.merges, budget), state.identities.nextBorderOrder, budget);
  if (axes.rowFormats === sheet.rowFormats && axes.columnFormats === sheet.columnFormats && !cells.changes.length && borders.edges === sheet.borderEdges && conditionalFormats === currentConditional && dataValidationRules === currentValidation)
    return {status: "unchanged"};
  const sheets = {...document.sheets, [sheetId]: {
    ...postSheet, cells: cells.cells, borderEdges: borders.edges,
    gridRows: Math.max(sheet.gridRows, cells.requiredRows), gridCols: Math.max(sheet.gridCols, cells.requiredCols),
    ...(conditionalFormats === currentConditional ? {} : {conditionalFormats}),
    ...(dataValidationRules === currentValidation ? {} : {dataValidationRules}),
  }};
  const namedRanges = prepareNameGridGrowth(document.namedRanges, document.sheets, sheets, budget);
  const tables = prepareTableTotalOverrides(document.tables, sheetId, cells.changes, budget, true);
  return {status: "prepared", cellChanges: cells.changes, state: ownData({...state, document: {...document, sheets, namedRanges, tables}})};
}
