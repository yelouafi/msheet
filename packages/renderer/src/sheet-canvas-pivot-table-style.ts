import type {
  SpreadsheetPivotTableCellStyleReadModel,
} from "@msheet/session";
import type { CanvasTableCellStyle } from "./sheet-canvas-types";

interface CanvasPivotTablePalette {
  bandedColumnFill: string;
  bandedRowFill: string;
  headerFill: string;
  headerText: string;
  rowHeaderFill: string;
  totalFill: string;
}

const PIVOT_TABLE_PALETTES = {
  lightGreen: {
    bandedColumnFill: "#f6fbf3",
    bandedRowFill: "#edf6e9",
    headerFill: "#d9ead3",
    headerText: "#1f2937",
    rowHeaderFill: "#f2f8ef",
    totalFill: "#e2f0d9",
  },
  mediumGreen: {
    bandedColumnFill: "#f2f8ee",
    bandedRowFill: "#e7f1e2",
    headerFill: "#548235",
    headerText: "#ffffff",
    rowHeaderFill: "#e2f0d9",
    totalFill: "#c6e0b4",
  },
} satisfies Record<
  Exclude<SpreadsheetPivotTableCellStyleReadModel["styleId"], "none">,
  CanvasPivotTablePalette
>;

const TOTAL_ROLES = new Set<
  SpreadsheetPivotTableCellStyleReadModel["role"]
>([
  "subtotalLabel",
  "grandTotalLabel",
  "rowSubtotal",
  "columnSubtotal",
  "subtotal",
  "rowGrandTotal",
  "columnGrandTotal",
  "grandTotal",
]);

const COLUMN_HEADER_ROLES = new Set<
  SpreadsheetPivotTableCellStyleReadModel["role"]
>([
  "columnFieldHeader",
  "columnMember",
  "measureHeader",
]);

const ROW_HEADER_ROLES = new Set<
  SpreadsheetPivotTableCellStyleReadModel["role"]
>([
  "rowFieldHeader",
  "rowMember",
]);

export function getCanvasPivotTableCellStyle(
  model: SpreadsheetPivotTableCellStyleReadModel | undefined,
): CanvasTableCellStyle | null {
  if (!model || model.styleId === "none") return null;

  const palette = PIVOT_TABLE_PALETTES[model.styleId];
  if (TOTAL_ROLES.has(model.role)) {
    return {
      backgroundColor: palette.totalFill,
      bold: true,
    };
  }

  if (
    model.showColumnHeaders
    && (
      model.bodyRowIndex < 0
      || COLUMN_HEADER_ROLES.has(model.role)
    )
  ) {
    return {
      backgroundColor: palette.headerFill,
      bold: true,
      textColor: palette.headerText,
    };
  }

  if (model.showRowHeaders && ROW_HEADER_ROLES.has(model.role)) {
    return {
      backgroundColor: palette.rowHeaderFill,
      bold: model.role === "rowFieldHeader",
    };
  }

  const bandedRow = model.bandedRows
    && model.bodyRowIndex >= 0
    && model.bodyRowIndex % 2 === 0;
  const bandedColumn = model.bandedColumns
    && model.dataColumnIndex >= 0
    && model.dataColumnIndex % 2 === 0;
  return {
    backgroundColor: bandedRow
      ? palette.bandedRowFill
      : bandedColumn
        ? palette.bandedColumnFill
        : null,
  };
}
