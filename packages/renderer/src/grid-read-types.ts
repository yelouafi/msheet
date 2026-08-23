import type {
  CellReadModel,
  SpreadsheetGridReadSessionApi,
} from "@msheet/session";

export type GridReadDocument = ReturnType<
  SpreadsheetGridReadSessionApi["getDocumentState"]
>;
export type GridReadCell = NonNullable<CellReadModel["cell"]>;
export type GridReadTable = GridReadDocument["tables"][string];
export type GridReadWorksheet = GridReadDocument["sheets"][string];
