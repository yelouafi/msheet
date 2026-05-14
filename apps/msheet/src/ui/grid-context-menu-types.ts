import type {
  GridContextMenuCommand,
  GridContextMenuCommandModel,
  GridContextMenuKind,
  GridContextMenuModel,
  GridContextMenuSectionVisibility,
} from "./spreadsheet-ui-session";

export type {
  GridContextMenuCommand,
  GridContextMenuCommandModel,
  GridContextMenuKind,
  GridContextMenuModel,
  GridContextMenuSectionVisibility,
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
