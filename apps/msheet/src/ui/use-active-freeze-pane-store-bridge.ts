import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { normalizeFreezePaneState } from "./freeze-pane-layout";

export function useActiveFreezePaneStoreBridge() {
  const rows = useSpreadsheetStore((state) => state.config.rows);
  const cols = useSpreadsheetStore((state) => state.config.cols);
  const frozenRows = useSpreadsheetStore((state) =>
    state.sheets[state.activeSheetId]?.frozenRows ?? 0
  );
  const frozenColumns = useSpreadsheetStore((state) =>
    state.sheets[state.activeSheetId]?.frozenColumns ?? 0
  );

  return useMemo(
    () => normalizeFreezePaneState({ frozenRows, frozenColumns }, rows, cols),
    [cols, frozenColumns, frozenRows, rows],
  );
}
