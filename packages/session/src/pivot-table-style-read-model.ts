import type {PivotStyleId} from "@msheet/core/pivot-definition";
import type {PivotTabularCellRole} from "@msheet/pivot";

/** Semantic cell styling shared by current grid and print consumers. */
export interface PivotTableCellStyleReadModel {
  bandedColumns: boolean;
  bandedRows: boolean;
  bodyRowIndex: number;
  dataColumnIndex: number;
  role: PivotTabularCellRole;
  showColumnHeaders: boolean;
  showRowHeaders: boolean;
  styleId: PivotStyleId;
}

