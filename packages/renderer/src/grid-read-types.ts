import type {DeepReadonly} from "@msheet/core/readonly";
import type {CellData, SpreadsheetTable, Worksheet} from "@msheet/core/types";

/** Format-neutral domain shapes accepted by shared canvas primitives. */
export type GridReadCell = DeepReadonly<CellData>;
export type GridReadTable = DeepReadonly<SpreadsheetTable>;
export type GridReadWorksheet = DeepReadonly<Worksheet>;
