import type { GridContextMenuKind } from "./grid-context-menu-types";
import type { UiMessageKey } from "./ui-i18n";

interface GridContextMenuVisibilityInput {
  canClearFilter: boolean;
  canCreateFilter: boolean;
  canFilterByCellValue: boolean;
  canHideColumns: boolean;
  canHideRows: boolean;
  canShowHiddenColumns: boolean;
  canShowHiddenRows: boolean;
  kind: GridContextMenuKind;
}

export interface GridContextMenuVisibility {
  showColumnActions: boolean;
  showColumnVisibilityActions: boolean;
  showFilterActions: boolean;
  showRowActions: boolean;
  showRowVisibilityActions: boolean;
  showStructuralActions: boolean;
}

export function getGridContextMenuVisibility({
  canClearFilter,
  canCreateFilter,
  canFilterByCellValue,
  canHideColumns,
  canHideRows,
  canShowHiddenColumns,
  canShowHiddenRows,
  kind,
}: GridContextMenuVisibilityInput): GridContextMenuVisibility {
  const showRowActions = kind !== "column";
  const showColumnActions = kind !== "row";

  return {
    showColumnActions,
    showColumnVisibilityActions: kind === "column" && (canHideColumns || canShowHiddenColumns),
    showFilterActions: kind === "cell" && (canCreateFilter || canFilterByCellValue || canClearFilter),
    showRowActions,
    showRowVisibilityActions: kind === "row" && (canHideRows || canShowHiddenRows),
    showStructuralActions: showRowActions || showColumnActions,
  };
}

export function getGridContextMenuAriaLabelKey(kind: GridContextMenuKind): UiMessageKey {
  if (kind === "row") return "contextMenu.rowActions";
  if (kind === "column") return "contextMenu.columnActions";
  return "contextMenu.cellActions";
}
