import type {CellCoord} from "@msheet/core/types";
import type {ValidationFeedback} from "./validation-issue";

/** Transient receipts describe each operation at its position in a batch.
 * They are published only after the whole command succeeds, never in history. */
export interface WorkbookDuplicateRemovalResult {
  readonly sheetId: string;
  readonly tableId?: string;
  readonly range: {readonly start: CellCoord; readonly end: CellCoord};
  readonly removedRowCount: number;
  readonly uniqueRowCount: number;
}
export interface WorkbookCommandFeedback extends ValidationFeedback {
  readonly duplicateRemovals?: readonly WorkbookDuplicateRemovalResult[];
}
