import { useRef } from "react";
import {
  addSheet,
  removeSheet,
  renameSheet,
  setActiveSheet,
} from "../store/sheet-tabs-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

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
  addSheet: () => void;
  removeSheet: (sheetId: string) => void;
  renameSheet: (sheetId: string, name: string) => void;
  setActiveSheet: (sheetId: string) => void;
  sheetNames: SheetTab[];
}

export function useSheetTabsStoreBridge(): SheetTabsStoreBridge {
  const sheetNames = useSheetNames();
  const activeSheetId = useActiveSheetId();

  return {
    activeSheetId,
    addSheet,
    removeSheet,
    renameSheet,
    setActiveSheet,
    sheetNames,
  };
}
