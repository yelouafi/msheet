import type { BorderLineStyle } from "@msheet/core/types";
import type { SpreadsheetClipboard } from "./clipboard";
import type { CellCoord, SelectionState } from "@msheet/core/types";
import type { HistoryEntry } from "./history";

export interface SpreadsheetRuntimeState {
  activeSheetId: string;
  selection: SelectionState;
  editingCell: CellCoord | null;
  editingSheetId: string | null;
  editValue: string;
  editCursorPos: number;
  formulaRefAnchor: CellCoord | null;
  formulaRefCurrent: CellCoord | null;
  formulaRefSheetId: string | null;
  formulaRefInsertPos: number;
  formulaRefLength: number;
  undoStack: HistoryEntry[];
  redoStack: HistoryEntry[];
  clipboard: SpreadsheetClipboard | null;
  clipboardMode: "copy" | "cut" | null;
  nextBorderColor: string;
  nextBorderWidth: number;
  nextBorderLineStyle: BorderLineStyle;
}
