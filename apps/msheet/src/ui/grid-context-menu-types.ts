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
import type { GridRuntimeContextMenuState } from "./spreadsheet-ui-renderer";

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

export type GridContextMenuRuntimeState =
  GridRuntimeContextMenuState<GridContextMenuKind>;

export interface GridContextMenuRuntimePayload {
  model: GridContextMenuModel;
  state: GridContextMenuRuntimeState;
}

export interface GridContextMenuActions {
  dispatchCommand: GridContextMenuCommandDispatcher;
}
