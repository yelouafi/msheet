import { useRef } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;
type SheetTab = { id: string; name: string };

function useActiveSheetId(): string {
  return useSpreadsheetStore((s) => s.activeSheetId);
}

function useSheetNames(): SheetTab[] {
  const prevRef = useRef<SheetTab[]>([]);
  return useSpreadsheetStore((s) => {
    const next = s.sheetOrder.map((id) => ({ id, name: s.sheets[id].name }));
    const prev = prevRef.current;
    if (
      prev.length === next.length &&
      prev.every((p, i) => p.id === next[i].id && p.name === next[i].name)
    ) {
      return prev;
    }
    prevRef.current = next;
    return next;
  });
}

export interface SheetTabsStoreBridge {
  activeSheetId: string;
  addSheet: SpreadsheetStoreState["addSheet"];
  removeSheet: SpreadsheetStoreState["removeSheet"];
  renameSheet: SpreadsheetStoreState["renameSheet"];
  setActiveSheet: SpreadsheetStoreState["setActiveSheet"];
  sheetNames: SheetTab[];
}

export function useSheetTabsStoreBridge(): SheetTabsStoreBridge {
  const sheetNames = useSheetNames();
  const activeSheetId = useActiveSheetId();
  const setActiveSheet = useSpreadsheetStore((state) => state.setActiveSheet);
  const addSheet = useSpreadsheetStore((state) => state.addSheet);
  const removeSheet = useSpreadsheetStore((state) => state.removeSheet);
  const renameSheet = useSpreadsheetStore((state) => state.renameSheet);

  return {
    activeSheetId,
    addSheet,
    removeSheet,
    renameSheet,
    setActiveSheet,
    sheetNames,
  };
}
