import { MAX_ROWS, MAX_COLS } from "@msheet/core/cell-address";
import { decodeDocumentAxisFormats } from "./features/document-axis-formats";
import {planAuthoredCellPages} from "./authored-cell-pages";
import { MAX_THREADED_COMMENTS_PER_SHEET } from "@msheet/core/threaded-comments";
import { storedCellFieldsInRange } from "./internal/cell-store";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import { readDocumentRecord } from "./model/document-record";
import { documentSheetFields } from "./model/document-sheet-fields";
import type { AuthoredSheet } from "./model/workbook";
import { decodeDocumentSheetHeaders } from "./features/document-sheet-headers";
import { planDocumentAuthoredCells } from "./features/document-authored-cells";
import { decodeDocumentBorders } from "./features/document-borders";
import { decodeDocumentAxisMap, decodeDocumentMerges } from "./features/document-sheet-geometry";
import { decodeDocumentOutline } from "./features/document-outline";
import { decodeDocumentFilters } from "./features/document-filters";
import { decodeDocumentDataValidation } from "./features/document-data-validation";
import { decodeDocumentConditionalFormats } from "./features/document-conditional-formats";
import { decodeDocumentProtection } from "./features/document-protection";
import { decodeDocumentPrintSettings } from "./features/document-print-settings";

/** Private loading composition, never a feature capability. Returns authored
 * sheets only after every payload succeeds under one budget. Cross-workbook
 * references and authored/calculated/generated ownership are validated later,
 * before any runtime construction or publication. */
export function* planDecodeDocumentSheets(input: unknown, order: unknown, workbookName: string | null, budget: CalculationBudget, allowPages = false) {
  const catalog = decodeDocumentSheetHeaders(input, order, workbookName, budget);
  const sheets: Record<string, Immutable<AuthoredSheet>> = Object.create(null);
  let nextBorderOrder = 1;
  for (const id of catalog.sheetOrder) {
    yield;
    const descriptor = Object.getOwnPropertyDescriptor(input, id);
    if (!descriptor || !("value" in descriptor)) throw new TypeError("Invalid document sheet entry.");
    const source = readDocumentRecord(descriptor.value, documentSheetFields), header = catalog.sheets[id];
    const grid = {rows: header.gridRows, cols: header.gridCols};
    let cells;
    if (allowPages && !Array.isArray(source.cells)) {
      cells = yield* planAuthoredCellPages(source.cells, grid, budget);
    } else cells = yield* planDocumentAuthoredCells(source.cells, grid, budget);
    let commentCount = 0, work = 0;
    for (const [, , read] of storedCellFieldsInRange(cells, 0, 0, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER)) {
      if (++work % 1024 === 0) yield;
      budget.charge("maxCellReads", 1);
      commentCount += (read(["commentThread", "comments", "length"]) as number | undefined) ?? 0;
      if (commentCount > MAX_THREADED_COMMENTS_PER_SHEET) throw new TypeError("Document exceeds worksheet comment limit.");
    }
    const borders = decodeDocumentBorders(source.borderEdges, grid, budget);
    nextBorderOrder = Math.max(nextBorderOrder, borders.nextOrder);
    sheets[id] = ownData({ ...header, cells, borderEdges: borders.edges,
      merges: decodeDocumentMerges(source.merges, grid, budget),
      ...(source.rowFormats === undefined ? {} : {rowFormats: decodeDocumentAxisFormats(source.rowFormats, "row", MAX_ROWS, budget)}),
      ...(source.columnFormats === undefined ? {} : {columnFormats: decodeDocumentAxisFormats(source.columnFormats, "column", MAX_COLS, budget)}),
      columnWidths: decodeDocumentAxisMap(source.columnWidths, grid.cols, "dimension", budget),
      rowHeights: decodeDocumentAxisMap(source.rowHeights, grid.rows, "dimension", budget),
      ...(source.hiddenRows === undefined ? {} : {hiddenRows: decodeDocumentAxisMap(source.hiddenRows, grid.rows, "visibility", budget)}),
      ...(source.hiddenColumns === undefined ? {} : {hiddenColumns: decodeDocumentAxisMap(source.hiddenColumns, grid.cols, "visibility", budget)}),
      ...(source.rowGroups === undefined ? {} : {rowGroups: decodeDocumentOutline(source.rowGroups, grid.rows, budget)}),
      ...(source.columnGroups === undefined ? {} : {columnGroups: decodeDocumentOutline(source.columnGroups, grid.cols, budget)}),
      ...(source.filters === undefined ? {} : {filters: decodeDocumentFilters(source.filters, grid, budget)}),
      ...(source.conditionalFormats === undefined ? {} : {conditionalFormats: decodeDocumentConditionalFormats(source.conditionalFormats, grid, budget, id, header.name)}),
      ...(source.dataValidationRules === undefined ? {} : {dataValidationRules: decodeDocumentDataValidation(source.dataValidationRules, grid, budget, id)}),
      ...(source.protection === undefined ? {} : {protection: decodeDocumentProtection(source.protection, grid, budget)}),
      ...(source.printSettings === undefined ? {} : {printSettings: decodeDocumentPrintSettings(source.printSettings, grid, budget)}),
    });
  }
  return ownData({sheets, sheetOrder: catalog.sheetOrder, nextBorderOrder});
}

export function decodeDocumentSheets(...args: Parameters<typeof planDecodeDocumentSheets>) {
  const plan = planDecodeDocumentSheets(...args);
  let step = plan.next(); while (!step.done) step = plan.next();
  return step.value;
}
