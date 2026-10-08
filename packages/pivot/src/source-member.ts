import type { CellValue } from "@msheet/core/types";

/** A member count in a captured source dataset, independent of workbook lifecycle. */
export interface PivotSourceMember {
  fieldId: string;
  value: CellValue;
  count: number;
}
