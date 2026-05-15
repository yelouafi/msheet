import { GridContextMenu } from "./GridContextMenu";
import type { GridContextMenuState } from "./grid-context-menu-types";
import { useGridContextMenuActions } from "./use-grid-context-menu-actions";
import { useGridContextMenuModel } from "./use-grid-context-menu-model";

interface GridContextMenuLayerProps {
  contextMenu: GridContextMenuState | null;
  onClose: () => void;
}

export function GridContextMenuLayer({
  contextMenu,
  onClose,
}: GridContextMenuLayerProps) {
  const contextMenuModel = useGridContextMenuModel(contextMenu?.kind ?? null);
  const contextMenuActions = useGridContextMenuActions(contextMenuModel);

  if (!contextMenu || !contextMenuModel) return null;

  return (
    <GridContextMenu
      x={contextMenu.x}
      y={contextMenu.y}
      kind={contextMenu.kind}
      onClose={onClose}
      {...contextMenuModel}
      {...contextMenuActions}
    />
  );
}
