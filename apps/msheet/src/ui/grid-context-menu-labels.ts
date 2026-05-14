import type { GridContextMenuKind } from "./grid-context-menu-types";
import type { UiMessageKey } from "./ui-i18n";

export function getGridContextMenuAriaLabelKey(kind: GridContextMenuKind): UiMessageKey {
  if (kind === "row") return "contextMenu.rowActions";
  if (kind === "column") return "contextMenu.columnActions";
  return "contextMenu.cellActions";
}
