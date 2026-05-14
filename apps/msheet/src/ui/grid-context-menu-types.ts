import type {
  GridContextMenuKind,
  GridContextMenuModel,
  GridContextMenuSectionVisibility,
  SpreadsheetPasteSpecialMode,
} from "./spreadsheet-ui-session";

export type {
  GridContextMenuKind,
  GridContextMenuModel,
  GridContextMenuSectionVisibility,
};

export type GridContextMenuCommand =
  | { kind: "clearAll" }
  | { kind: "clearContent" }
  | { kind: "clearFilter" }
  | { kind: "clearFormatting" }
  | { kind: "copy" }
  | { kind: "createFilter" }
  | { kind: "cut" }
  | { kind: "deleteColumns" }
  | { kind: "deleteRows" }
  | { kind: "deleteTableColumns" }
  | { kind: "deleteTableRows" }
  | { kind: "filterByCellValue" }
  | { kind: "hideColumns" }
  | { kind: "hideRows" }
  | { kind: "insertClipboardCells"; shift: "down" | "right" }
  | { kind: "insertColumnsLeft" }
  | { kind: "insertColumnsRight" }
  | { kind: "insertRowsAbove" }
  | { kind: "insertRowsBelow" }
  | { kind: "insertTableColumnsLeft" }
  | { kind: "insertTableColumnsRight" }
  | { kind: "insertTableRowsAbove" }
  | { kind: "insertTableRowsBelow" }
  | { kind: "paste" }
  | { kind: "pasteSpecial"; mode: SpreadsheetPasteSpecialMode }
  | { kind: "showHiddenColumns" }
  | { kind: "showHiddenRows" };

export type GridContextMenuCommandDispatcher = (command: GridContextMenuCommand) => void;

export interface GridContextMenuState {
  x: number;
  y: number;
  kind: GridContextMenuKind;
}

export interface GridContextMenuActions {
  dispatchCommand: GridContextMenuCommandDispatcher;
}
