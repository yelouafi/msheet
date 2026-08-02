import { GridContextMenu } from "./GridContextMenu";
import type {
  GridContextMenuRuntimePayload,
} from "./grid-context-menu-types";
import { useGridContextMenuCommandRegistry } from "./use-grid-context-menu-command-registry";

interface GridContextMenuLayerProps {
  contextMenu: GridContextMenuRuntimePayload | null;
  onClose: () => void;
}

export function GridContextMenuLayer({
  contextMenu,
  onClose,
}: GridContextMenuLayerProps) {
  const commandRegistry = useGridContextMenuCommandRegistry(
    contextMenu?.model ?? null,
  );

  if (!contextMenu) return null;

  const {
    anchorPoint,
    model,
    state,
  } = contextMenu;

  return (
    <GridContextMenu
      kind={state.kind}
      anchorPoint={anchorPoint}
      onClose={onClose}
      {...model}
      {...commandRegistry}
    />
  );
}
