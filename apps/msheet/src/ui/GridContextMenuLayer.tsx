import { GridContextMenu } from "./GridContextMenu";
import type { GridContextMenuState } from "./grid-context-menu-types";
import { useGridContextMenuCommands } from "./use-grid-context-menu-commands";
import { useGridContextMenuModel } from "./use-grid-context-menu-model";

interface GridContextMenuLayerProps {
  cols: number;
  contextMenu: GridContextMenuState | null;
  hiddenColumnsKey: string;
  hiddenRowsKey: string;
  onClose: () => void;
  rows: number;
}

export function GridContextMenuLayer({
  cols,
  contextMenu,
  hiddenColumnsKey,
  hiddenRowsKey,
  onClose,
  rows,
}: GridContextMenuLayerProps) {
  const contextMenuModel = useGridContextMenuModel({
    cols,
    hiddenColumnsKey,
    hiddenRowsKey,
    rows,
  });
  const contextMenuCommands = useGridContextMenuCommands();

  if (!contextMenu) return null;

  return (
    <GridContextMenu
      x={contextMenu.x}
      y={contextMenu.y}
      kind={contextMenu.kind}
      onClose={onClose}
      {...contextMenuModel}
      {...contextMenuCommands}
    />
  );
}
