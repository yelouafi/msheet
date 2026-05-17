import {
  freezeFirstColumn,
  freezePanesAtActiveCell,
  freezeTopRow,
  unfreezePanes,
} from "../store/toolbar-freeze-pane-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export interface ToolbarFreezePaneStoreBridge {
  frozenColumns: number;
  frozenRows: number;
  freezeFirstColumn: () => boolean;
  freezePanesAtActiveCell: () => boolean;
  freezeTopRow: () => boolean;
  unfreezePanes: () => boolean;
}

export function useToolbarFreezePaneStoreBridge(): ToolbarFreezePaneStoreBridge {
  const frozenRows = useSpreadsheetStore((state) =>
    state.sheets[state.activeSheetId]?.frozenRows ?? 0
  );
  const frozenColumns = useSpreadsheetStore((state) =>
    state.sheets[state.activeSheetId]?.frozenColumns ?? 0
  );

  return {
    frozenColumns,
    frozenRows,
    freezeFirstColumn,
    freezePanesAtActiveCell,
    freezeTopRow,
    unfreezePanes,
  };
}
