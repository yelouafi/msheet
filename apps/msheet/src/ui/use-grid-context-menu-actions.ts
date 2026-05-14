import { useMemo } from "react";
import type { GridContextMenuActions } from "./grid-context-menu-types";
import { useGridCommandStoreBridge } from "./use-grid-command-store-bridge";

export function useGridContextMenuActions(): GridContextMenuActions {
  const commands = useGridCommandStoreBridge();

  return useMemo(
    () => ({
      dispatchCommand: commands.dispatchGridContextMenuCommand,
    }),
    [commands],
  );
}
