import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export interface BorderOverlayStoreBridge {
  borderEdgesKey: string;
  filteredRowsKey: string;
  hiddenColumnsKey: string;
  hiddenRowsKey: string;
  mergesKey: string;
}

export function useBorderOverlayStoreBridge(): BorderOverlayStoreBridge {
  const borderEdgesKey = useSpreadsheetStore((state) =>
    JSON.stringify(state.sheets[state.activeSheetId]?.borderEdges ?? {}),
  );
  const mergesKey = useSpreadsheetStore((state) =>
    JSON.stringify(state.sheets[state.activeSheetId]?.merges ?? {}),
  );
  const hiddenColumnsKey = useSpreadsheetStore((state) =>
    JSON.stringify(state.sheets[state.activeSheetId]?.hiddenColumns ?? {}),
  );
  const hiddenRowsKey = useSpreadsheetStore((state) =>
    JSON.stringify(state.sheets[state.activeSheetId]?.hiddenRows ?? {}),
  );
  const filteredRowsKey = useSpreadsheetStore((state) =>
    JSON.stringify(state.sheets[state.activeSheetId]?.filteredRows ?? {}),
  );

  return useMemo(() => ({
    borderEdgesKey,
    filteredRowsKey,
    hiddenColumnsKey,
    hiddenRowsKey,
    mergesKey,
  }), [
    borderEdgesKey,
    filteredRowsKey,
    hiddenColumnsKey,
    hiddenRowsKey,
    mergesKey,
  ]);
}
