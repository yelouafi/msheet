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
import type {
  GridContextMenuViewModel,
  GridRuntimeContextMenuState,
} from "./spreadsheet-ui-renderer";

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

export type GridContextMenuRuntimePayload =
  GridContextMenuViewModel<GridContextMenuKind, GridContextMenuModel>;

export interface GridContextMenuActions {
  dispatchCommand: GridContextMenuCommandDispatcher;
}
