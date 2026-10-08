import type { CellSource } from "@msheet/core/types";
import type { PivotGeneratedRegion } from "@msheet/pivot";
import type { CellStore } from "../internal/cell-store";
import type { StoredValue } from "./value";

export interface GeneratedCell {
  readonly pivotId: string;
  readonly value: StoredValue;
  readonly displayFormat?: string;
  readonly indentLevel?: number;
  readonly source?: CellSource;
}

/** Generated content has its own ownership; authored cells remain untouched. */
export interface GeneratedSheet {
  readonly cells: CellStore<GeneratedCell>;
  readonly regions: readonly PivotGeneratedRegion[];
}
