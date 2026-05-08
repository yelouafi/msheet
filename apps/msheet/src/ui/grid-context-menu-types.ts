import type { SpreadsheetPasteSpecialMode } from "./spreadsheet-ui-session";

export type GridContextMenuKind = "cell" | "row" | "column";

export interface GridContextMenuState {
  x: number;
  y: number;
  kind: GridContextMenuKind;
}

export interface GridContextMenuActions {
  onClearContent: () => void;
  onClearFormatting: () => void;
  onClearAll: () => void;
  onCreateFilter: () => void;
  onFilterByCellValue: () => void;
  onClearFilter: () => void;
  onCopy: () => void;
  onCut: () => void;
  onInsertClipboardCells: (shift: "down" | "right") => void;
  onPaste: () => void;
  onPasteSpecial: (mode: SpreadsheetPasteSpecialMode) => void;
  onHideRows: () => void;
  onShowHiddenRows: () => void;
  onInsertRowsAbove: () => void;
  onInsertRowsBelow: () => void;
  onDeleteRows: () => void;
  onInsertTableRowsAbove: () => void;
  onInsertTableRowsBelow: () => void;
  onDeleteTableRows: () => void;
  onInsertTableColumnsLeft: () => void;
  onInsertTableColumnsRight: () => void;
  onDeleteTableColumns: () => void;
  onHideColumns: () => void;
  onShowHiddenColumns: () => void;
  onInsertColumnsLeft: () => void;
  onInsertColumnsRight: () => void;
  onDeleteColumns: () => void;
}
