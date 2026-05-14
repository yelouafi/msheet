import { useMemo } from "react";
import { useShallow } from "zustand/react/shallow";
import { useSelectionSpillAnchor } from "../store/fill-handle-selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { SpreadsheetStore } from "../store/spreadsheet-store-types";
import type { GridRendererSessionSnapshot } from "./spreadsheet-ui-renderer";

export type AppGridRendererSessionSnapshot = GridRendererSessionSnapshot;

export type GridRendererSessionSnapshotSelectorState = Pick<
  SpreadsheetStore,
  "activeSheetId" | "editingCell" | "selection" | "tables"
>;

export function selectGridRendererSessionSnapshot(
  state: GridRendererSessionSnapshotSelectorState,
  spillAnchor: AppGridRendererSessionSnapshot["spillAnchor"] = null,
): AppGridRendererSessionSnapshot {
  return {
    activeSheetId: state.activeSheetId,
    editingCell: state.editingCell,
    selection: state.selection,
    spillAnchor,
    tables: state.tables,
  };
}

export function useGridRendererSessionSnapshot(): AppGridRendererSessionSnapshot {
  const storeSnapshot = useSpreadsheetStore(
    useShallow((state) => selectGridRendererSessionSnapshot(state)),
  );
  const spillAnchor = useSelectionSpillAnchor();

  return useMemo(
    () => ({
      ...storeSnapshot,
      spillAnchor,
    }),
    [
      spillAnchor,
      storeSnapshot,
    ],
  );
}
