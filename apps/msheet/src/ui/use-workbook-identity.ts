import { useEffect, useSyncExternalStore } from "react";
import {
  getWorkbookIdentity,
  setWorkbookDisplayName,
  subscribeWorkbookIdentity,
} from "../workbook-identity";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  syncSpreadsheetRuntimeWorkbookName,
} from "../store/spreadsheet-session-runtime-binding";

export function useWorkbookIdentity() {
  return useSyncExternalStore(
    subscribeWorkbookIdentity,
    getWorkbookIdentity,
    getWorkbookIdentity,
  );
}

export function useSetWorkbookDisplayName() {
  return setWorkbookDisplayName;
}

export function useSyncRuntimeWorkbookName(name: string | null): void {
  const runtimeId = useSpreadsheetStore((state) => state.runtimeId);
  useEffect(() => {
    syncSpreadsheetRuntimeWorkbookName(name);
  }, [name, runtimeId]);
}
