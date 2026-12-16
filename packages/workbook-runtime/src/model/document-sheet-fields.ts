import type { WorkbookDocumentSheet } from "../workbook-document";

/** Shared declared-field contract for header inspection and full decoding. */
export const documentSheetFields = ["id", "name", "gridRows", "gridCols", "visibility", "showGridlines", "showZeros", "zoom", "frozenRows", "frozenColumns", "tabColor",
      "rowFormats", "columnFormats", "cells", "borderEdges", "merges", "columnWidths", "defaultRowHeight", "rowHeights", "hiddenRows", "hiddenColumns", "rowGroups", "columnGroups",
      "filters", "conditionalFormats", "dataValidationRules", "printSettings", "protection"] as const satisfies readonly (keyof WorkbookDocumentSheet)[];
