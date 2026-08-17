import { useCallback, useEffect, useSyncExternalStore } from "react";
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
  const runtimeId = useSpreadsheetStore((state) => state.runtimeId);
  return useCallback((name: string | null) => {
    setWorkbookDisplayName(syncSpreadsheetRuntimeWorkbookName(name));
  }, [runtimeId]);
}

export function useSyncRuntimeWorkbookName(name: string | null): void {
  const runtimeId = useSpreadsheetStore((state) => state.runtimeId);
  useEffect(() => {
    const runtimeName = syncSpreadsheetRuntimeWorkbookName(name);
    if (runtimeName !== (name?.trim() || null)) {
      setWorkbookDisplayName(runtimeName);
    }
  }, [name, runtimeId]);
}
