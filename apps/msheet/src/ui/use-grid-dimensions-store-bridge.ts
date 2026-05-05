import { useSpreadsheetStore } from "../store/spreadsheet-store";

export interface GridDimensionsStoreBridge {
  cols: number;
  rows: number;
}

export function useGridDimensionsStoreBridge(): GridDimensionsStoreBridge {
  const rows = useSpreadsheetStore((state) => state.config.rows);
  const cols = useSpreadsheetStore((state) => state.config.cols);

  return {
    cols,
    rows,
  };
}
