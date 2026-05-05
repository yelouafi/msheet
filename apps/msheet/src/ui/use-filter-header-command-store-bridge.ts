import { useCallback } from "react";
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

  return {
    clearFilterColumn,
    setFilterColumnCriterion,
    sortFilterRangeByColor,
    sortFilterRangeByColumn,
  };
}
