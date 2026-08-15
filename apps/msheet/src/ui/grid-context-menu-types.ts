import type {
  GridContextMenuCommand,
  GridContextMenuCommandItem,
  GridContextMenuCommandItemKind,
  GridContextMenuItem,
  GridContextMenuKind,
  GridContextMenuModel,
  GridContextMenuPasteSpecialItem,
  GridContextMenuPasteSpecialModeItem,
  GridContextMenuPivotSelectionItem,
  GridContextMenuRemoveDuplicatesItem,
  GridContextMenuSection,
  GridContextMenuSectionKind,
  GridContextMenuTableStructuralItem,
} from "./spreadsheet-ui-session";
import type {
  GridContextMenuViewModel,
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
  GridContextMenuPivotSelectionItem,
  GridContextMenuRemoveDuplicatesItem,
  GridContextMenuSection,
  GridContextMenuSectionKind,
  GridContextMenuTableStructuralItem,
};

export type GridContextMenuCommandDispatcher = (command: GridContextMenuCommand) => boolean;

export type GridContextMenuRuntimePayload =
  GridContextMenuViewModel<GridContextMenuKind, GridContextMenuModel>;

export interface GridContextMenuCommandRegistry {
  dispatchCommand: GridContextMenuCommandDispatcher;
}
