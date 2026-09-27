import type {
  CellCoord,
  SelectionState,
} from "@msheet/core/types";
import type {
  SpreadsheetEngine,
} from "@msheet/workbook";

export interface SheetSessionStatePatch {
  activeSheetId?: string;
  editingCell?: CellCoord | null;
  editingSheetId?: string | null;
  editCursorPos?: number;
  editorSelectionEnd?: number;
  editorSelectionStart?: number;
  editValue?: string;
  selection?: SelectionState;
}

export interface SheetSessionContext {
  readonly engine: SpreadsheetEngine;
  buildSelectionState(anchor: CellCoord, extent: CellCoord, sheetId: string): SelectionState;
  isFormulaMode(): boolean;
  resetEditingState(sheetId: string): SheetSessionStatePatch;
  setState(partial: SheetSessionStatePatch): void;

}

export interface SpreadsheetSheetsSessionApi {
  setActiveSheet(sheetId: string): boolean;
}

const FIRST_CELL: CellCoord = { row: 0, col: 0 };

export class SheetSessionFacet implements SpreadsheetSheetsSessionApi {
  constructor(private readonly context: SheetSessionContext) {}

  setActiveSheet(sheetId: string): boolean {
    if (this.context.engine.getSheetVisibility(sheetId) !== "visible") return false;
    if (this.context.isFormulaMode()) {
      this.context.setState({ activeSheetId: sheetId });
      return true;
    }
    this.context.setState({
      activeSheetId: sheetId,
      selection: this.context.buildSelectionState(FIRST_CELL, FIRST_CELL, sheetId),
      ...this.context.resetEditingState(sheetId),
    });
    return true;
  }

}
