import type {
  GridContextMenuCommand,
  GridContextMenuCommandItem,
  GridContextMenuCommandItemKind,
  GridContextMenuItem,
  GridContextMenuKind,
  GridContextMenuModel,
  GridContextMenuPasteSpecialItem,
  GridContextMenuPasteSpecialModeItem,
  GridContextMenuSection,
  GridContextMenuSectionKind,
  GridContextMenuTableStructuralItem,
} from "./spreadsheet-ui-session";

export type {
  GridContextMenuCommand,
  GridContextMenuCommandItem,
  GridContextMenuCommandItemKind,
  GridContextMenuItem,
  GridContextMenuKind,
  GridContextMenuModel,
  GridContextMenuPasteSpecialItem,
  GridContextMenuPasteSpecialModeItem,
  GridContextMenuSection,
  GridContextMenuSectionKind,
  GridContextMenuTableStructuralItem,
};

export type GridContextMenuCommandDispatcher = (command: GridContextMenuCommand) => void;

export interface GridContextMenuState {
  x: number;
  y: number;
  kind: GridContextMenuKind;
}

export interface GridContextMenuActions {
  dispatchCommand: GridContextMenuCommandDispatcher;
}
