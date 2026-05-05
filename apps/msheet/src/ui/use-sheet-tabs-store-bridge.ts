import { useActiveSheetId, useSheetNames } from "../store/selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;
type SheetTab = ReturnType<typeof useSheetNames>[number];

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
