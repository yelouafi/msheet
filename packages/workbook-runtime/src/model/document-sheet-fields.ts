import type { WorkbookDocumentSheet } from "../workbook-document";

/** Shared declared-field contract for header inspection and full decoding. */
export const documentSheetFields = ["id", "name", "gridRows", "gridCols", "visibility", "showGridlines", "showZeros", "zoom", "frozenRows", "frozenColumns", "tabColor",
      "rowFormats", "columnFormats", "cells", "borderEdges", "merges", "columnWidths", "defaultRowHeight", "rowHeights", "hiddenRows", "hiddenColumns", "rowGroups", "columnGroups",
      "filters", "conditionalFormats", "dataValidationRules", "printSettings", "protection"] as const satisfies readonly (keyof WorkbookDocumentSheet)[];

// Only presentation fields with no effect on calculation, row heights, or anything
// a revision-pinned draft depends on.
export const historyExemptSheetFields = ["zoom"] as const satisfies readonly (keyof WorkbookDocumentSheet)[];
