import { useCallback, useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type {
  WorksheetColorTarget,
  WorksheetFilterCriterion,
} from "./spreadsheet-ui-session";

export function useFilterHeaderCommandStoreBridge() {
  const sortFilterRangeByColumn = useCallback((col: number, order: "asc" | "desc") => (
    useSpreadsheetStore.getState().sortFilterRangeByColumn(col, order)
  ), []);

  const sortFilterRangeByColor = useCallback((
    col: number,
    target: WorksheetColorTarget,
    color?: string,
  ) => (
    useSpreadsheetStore.getState().sortFilterRangeByColor(col, target, color)
  ), []);

  const setFilterColumnCriterion = useCallback((
    col: number,
    criterion: WorksheetFilterCriterion,
  ) => (
    useSpreadsheetStore.getState().setFilterColumnCriterion(col, criterion)
  ), []);

  const clearFilterColumn = useCallback((col: number) => (
    useSpreadsheetStore.getState().clearFilterColumn(col)
  ), []);

  return useMemo(() => ({
    clearFilterColumn,
    setFilterColumnCriterion,
    sortFilterRangeByColor,
    sortFilterRangeByColumn,
  }), [
    clearFilterColumn,
    setFilterColumnCriterion,
    sortFilterRangeByColor,
    sortFilterRangeByColumn,
  ]);
}
