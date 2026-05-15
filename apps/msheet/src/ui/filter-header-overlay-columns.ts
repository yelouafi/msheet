import type {
  GridFilterHeaderButtonViewModel,
} from "./spreadsheet-ui-renderer";
import type {
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";

export type FilterHeaderOverlayColumn = GridFilterHeaderButtonViewModel<
  WorksheetFilterTarget,
  WorksheetFilterSort
>;
