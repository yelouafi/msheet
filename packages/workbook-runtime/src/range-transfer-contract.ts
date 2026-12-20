import type {AuthoredSheet, AuthoredWorkbook} from "./model/workbook";
import {REFERENCE_MOVE_DOCUMENT_FIELD_POLICY} from "./reference-move-document-contract";
import {ownData} from "./internal/owned-data";

/** Transfer is a selected-data capture. History always restores a complete
 * retained version; no field-based effect hint can reduce its scope. */
export const RANGE_TRANSFER_SHEET_FIELD_POLICY = ownData({
  id: "host", name: "host", gridRows: "host", gridCols: "host",
  cells: "include", borderEdges: "include", conditionalFormats: "include", dataValidationRules: "include", columnWidths: "include",
  // Axis captures separately include transferred runs and the full cross-axis
  // catalog; finite captures retain only clipped context, never sheet ownership.
  rowFormats: "exclude", columnFormats: "exclude",
  merges: "guard", visibility: "exclude", showGridlines: "exclude", showZeros: "exclude", zoom: "exclude", tabColor: "exclude", rowHeights: "axis-only", defaultRowHeight: "exclude",
  hiddenColumns: "axis-only", hiddenRows: "axis-only",
  // Axis captures and portable documents own an id-less top-level axisOutlines family, like axisFormats.
  rowGroups: "exclude", columnGroups: "exclude",
  frozenRows: "exclude", frozenColumns: "exclude", filters: "exclude", printSettings: "exclude", protection: "exclude",
} as const satisfies Record<keyof AuthoredSheet, "include" | "axis-only" | "host" | "guard" | "exclude">);
export const RANGE_TRANSFER_DOCUMENT_FIELD_POLICY = ownData({
  sheets: "visit", sheetOrder: "exclude", namedRanges: "exclude", tables: "exclude", pivotSources: "exclude",
  pivotTables: "exclude", sheetObjects: "exclude", defaultGrid: "exclude", settings: "exclude", customColors: "exclude", colorTheme: "exclude", defaultTextColor: "exclude",
} as const satisfies Record<keyof AuthoredWorkbook, "visit" | "exclude">);
export const RANGE_OPERATION_POLICY = ownData({
  transfer: RANGE_TRANSFER_DOCUMENT_FIELD_POLICY,
  referenceMove: REFERENCE_MOVE_DOCUMENT_FIELD_POLICY,
  history: "complete-version",
} as const);
export type RangeTransferField = {[Field in keyof AuthoredSheet]-?:
  typeof RANGE_TRANSFER_SHEET_FIELD_POLICY[Field] extends "include" | "axis-only" ? Field : never}[keyof AuthoredSheet];
export type RangeTransferSheetStores = Omit<Pick<AuthoredSheet, RangeTransferField>, "columnWidths" | "rowHeights" | "hiddenRows" | "hiddenColumns"> & Partial<Pick<AuthoredSheet, "columnWidths" | "rowHeights" | "hiddenRows" | "hiddenColumns">>;
