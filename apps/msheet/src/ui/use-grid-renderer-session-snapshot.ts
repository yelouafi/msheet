import { useShallow } from "zustand/react/shallow";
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
): AppGridRendererSessionSnapshot {
  return {
    activeSheetId: state.activeSheetId,
    editingCell: state.editingCell,
    selection: state.selection,
    tables: state.tables,
  };
}

export function useGridRendererSessionSnapshot(): AppGridRendererSessionSnapshot {
  return useSpreadsheetStore(
    useShallow(selectGridRendererSessionSnapshot),
  );
}
