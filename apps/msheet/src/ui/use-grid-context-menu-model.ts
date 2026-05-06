import { useMemo } from "react";
import {
  getGridContextMenuModel,
  parseHiddenAxisMap,
} from "./grid-context-menu-model-derived";
import { useGridContextMenuStoreBridge } from "./use-grid-context-menu-store-bridge";

interface UseGridContextMenuModelOptions {
  cols: number;
  hiddenColumnsKey: string;
  hiddenRowsKey: string;
  rows: number;
}

export function useGridContextMenuModel({
  cols,
  hiddenColumnsKey,
  hiddenRowsKey,
  rows,
}: UseGridContextMenuModelOptions) {
  const storeModel = useGridContextMenuStoreBridge();
  const hiddenColumns = useMemo(
    () => parseHiddenAxisMap(hiddenColumnsKey),
    [hiddenColumnsKey],
  );
  const hiddenRows = useMemo(
    () => parseHiddenAxisMap(hiddenRowsKey),
    [hiddenRowsKey],
  );

  return useMemo(() => getGridContextMenuModel({
    ...storeModel,
    cols,
    hiddenColumns,
    hiddenRows,
    rows,
  }), [
    cols,
    hiddenColumns,
    hiddenRows,
    rows,
    storeModel,
  ]);
}
