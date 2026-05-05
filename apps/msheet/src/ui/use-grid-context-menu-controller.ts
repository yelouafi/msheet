import { useCallback, useState } from "react";
import type { GridContextMenuState } from "./grid-context-menu-types";

export function useGridContextMenuController(): {
  closeContextMenu: () => void;
  contextMenu: GridContextMenuState | null;
  openContextMenu: (contextMenu: GridContextMenuState) => void;
} {
  const [contextMenu, setContextMenu] = useState<GridContextMenuState | null>(null);

  const closeContextMenu = useCallback(() => setContextMenu(null), []);
  const openContextMenu = useCallback((nextContextMenu: GridContextMenuState) => {
    setContextMenu(nextContextMenu);
  }, []);

  return {
    closeContextMenu,
    contextMenu,
    openContextMenu,
  };
}
