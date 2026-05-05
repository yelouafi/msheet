import { session } from "./spreadsheet-runtime";
import { useSpreadsheetStore } from "./spreadsheet-store";
import type { CellData, CellFormat, MergeSelectionMode } from "@msheet/session";

export function useActiveCellFormat(): CellFormat | undefined {
  return useSpreadsheetStore(() => session.getActiveCellData()?.format);
}

export function useActiveCellLabel(): string {
  return useSpreadsheetStore(() => session.getActiveCellLabel());
}

export function useActiveCellInput(): string {
  return useSpreadsheetStore(() => session.getActiveCellData()?.input ?? "");
}

export function useActiveCellValue(): CellData["value"] | null {
  return useSpreadsheetStore(() => session.getActiveCellData()?.value ?? null);
}

export function useHasSingleSelectionRange(): boolean {
  return useSpreadsheetStore(() => session.hasSingleSelectionRange());
}

export function useCanMergeSelection(mode: MergeSelectionMode): boolean {
  return useSpreadsheetStore(() => session.canMergeSelection(mode));
}

export function useHasMergeInSelection(): boolean {
  return useSpreadsheetStore(() => session.hasMergeInSelection());
}

export function useHasBorderInSelection(): boolean {
  return useSpreadsheetStore(() => session.hasBorderInSelection());
}
