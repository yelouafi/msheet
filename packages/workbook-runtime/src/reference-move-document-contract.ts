import type {AuthoredWorkbook} from "./model/workbook";
import {ownData, type Immutable} from "./internal/owned-data";

/** Every authored owner must choose a range-reference policy. Calculated stores
 * are rebuilt by the command root and are not authored reference owners. */
export const REFERENCE_MOVE_DOCUMENT_FIELD_POLICY = ownData({
  sheets: "visit", sheetOrder: "preserve", namedRanges: "visit", tables: "guard-and-visit",
  pivotSources: "dispatch", pivotTables: "preserve", sheetObjects: "dispatch",
  defaultGrid: "preserve", settings: "preserve", customColors: "preserve", colorTheme: "preserve", defaultTextColor: "preserve",
} as const satisfies Record<keyof AuthoredWorkbook, "visit" | "guard-and-visit" | "dispatch" | "preserve">);

type MovedDocumentField = {[Field in keyof AuthoredWorkbook]-?:
  typeof REFERENCE_MOVE_DOCUMENT_FIELD_POLICY[Field] extends "preserve" ? never : Field}[keyof AuthoredWorkbook];
export type ReferenceMoveDocumentFields = Immutable<Pick<AuthoredWorkbook, MovedDocumentField>>;

/** Reference rewriting is separate from physical cell/border transfer. */
export const REFERENCE_MOVE_SHEET_FIELD_POLICY = ownData({
  id: "preserve", name: "preserve", visibility: "preserve", showGridlines: "preserve", showZeros: "preserve", zoom: "preserve", tabColor: "preserve",
  gridRows: "preserve", gridCols: "preserve", cells: "rewrite", borderEdges: "preserve", merges: "guard",
  rowFormats: "preserve", columnFormats: "preserve",
  columnWidths: "preserve", rowHeights: "preserve", defaultRowHeight: "preserve", hiddenColumns: "preserve", hiddenRows: "preserve",
  rowGroups: "preserve", columnGroups: "preserve", frozenRows: "preserve", frozenColumns: "preserve",
  filters: "guard", conditionalFormats: "rewrite", dataValidationRules: "rewrite", printSettings: "preserve", protection: "preserve",
} as const satisfies Record<keyof import("./model/workbook").AuthoredSheet, "rewrite" | "guard" | "preserve">);
