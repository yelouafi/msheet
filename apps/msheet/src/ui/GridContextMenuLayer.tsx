import { GridContextMenu } from "./GridContextMenu";
import type {
  GridContextMenuRuntimePayload,
} from "./grid-context-menu-types";
import { useGridContextMenuActions } from "./use-grid-context-menu-actions";

interface GridContextMenuLayerProps {
  contextMenu: GridContextMenuRuntimePayload | null;
  onClose: () => void;
}

export function GridContextMenuLayer({
  contextMenu,
  onClose,
}: GridContextMenuLayerProps) {
  const contextMenuActions = useGridContextMenuActions(
    contextMenu?.model ?? null,
  );

  if (!contextMenu) return null;

  const {
    model,
    rootRect,
    state,
  } = contextMenu;

  return (
    <GridContextMenu
      kind={state.kind}
      rootRect={rootRect}
      onClose={onClose}
      {...model}
      {...contextMenuActions}
    />
  );
}
