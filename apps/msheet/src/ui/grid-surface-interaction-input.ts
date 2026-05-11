import type {
  GridCellPointResolver,
  GridSurfaceInteractionResolver,
} from "./grid-surface-interaction-resolver";
import type {
  SelectionState,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";

export interface GridSurfaceInteractionInput {
  cols: number;
  getCellFromPoint: GridCellPointResolver;
  interactionResolver: GridSurfaceInteractionResolver;
  rows: number;
  selection: SelectionState;
  startFillDrag: () => boolean;
  startTableResizeDrag: (table: SpreadsheetTable) => boolean;
}
