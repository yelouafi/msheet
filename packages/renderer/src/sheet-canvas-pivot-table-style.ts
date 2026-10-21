import type {
  PivotTableCellStyleReadModel,
} from "@msheet/session";
import type { CanvasTableCellStyle } from "./sheet-canvas-types";

import {PIVOT_TABLE_PALETTES} from "@msheet/core/pivot-definition";

const TOTAL_ROLES = new Set<
  PivotTableCellStyleReadModel["role"]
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
  PivotTableCellStyleReadModel["role"]
>([
  "columnFieldHeader",
  "columnMember",
  "measureHeader",
]);

const ROW_HEADER_ROLES = new Set<
  PivotTableCellStyleReadModel["role"]
>([
  "rowFieldHeader",
  "rowMember",
]);

export function getCanvasPivotTableCellStyle(
  model: PivotTableCellStyleReadModel | undefined,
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
