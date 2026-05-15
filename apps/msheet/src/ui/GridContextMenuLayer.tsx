import { GridContextMenu } from "./GridContextMenu";
import type {
  GridContextMenuModel,
  GridContextMenuState,
} from "./grid-context-menu-types";
import { useGridContextMenuActions } from "./use-grid-context-menu-actions";

interface GridContextMenuLayerProps {
  contextMenu: GridContextMenuState | null;
  model: GridContextMenuModel | null;
  onClose: () => void;
}

export function GridContextMenuLayer({
  contextMenu,
  model,
  onClose,
}: GridContextMenuLayerProps) {
  const contextMenuActions = useGridContextMenuActions(model);

  if (!contextMenu || !model) return null;

  return (
    <GridContextMenu
      x={contextMenu.x}
      y={contextMenu.y}
      kind={contextMenu.kind}
      onClose={onClose}
      {...model}
      {...contextMenuActions}
    />
  );
}
