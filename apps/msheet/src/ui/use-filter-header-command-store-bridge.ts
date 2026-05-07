import { useCallback, useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type {
  WorksheetColorTarget,
  WorksheetFilterCriterion,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";

export function useFilterHeaderCommandStoreBridge() {
  const sortFilterRangeByColumn = useCallback((col: number, order: "asc" | "desc") => (
    useSpreadsheetStore.getState().sortFilterRangeByColumn(col, order)
  ), []);

  const sortFilterTargetByColumn = useCallback((
    target: WorksheetFilterTarget,
    col: number,
    order: "asc" | "desc",
  ) => (
    useSpreadsheetStore.getState().sortFilterTargetByColumn(target, col, order)
  ), []);

  const sortFilterRangeByColor = useCallback((
    col: number,
    target: WorksheetColorTarget,
    color?: string,
  ) => (
    useSpreadsheetStore.getState().sortFilterRangeByColor(col, target, color)
  ), []);

  const sortFilterTargetByColor = useCallback((
    filterTarget: WorksheetFilterTarget,
    col: number,
    target: WorksheetColorTarget,
    color?: string,
  ) => (
    useSpreadsheetStore.getState().sortFilterTargetByColor(filterTarget, col, target, color)
  ), []);

  const setFilterColumnCriterion = useCallback((
    col: number,
    criterion: WorksheetFilterCriterion,
  ) => (
    useSpreadsheetStore.getState().setFilterColumnCriterion(col, criterion)
  ), []);

  const setFilterTargetColumnCriterion = useCallback((
    target: WorksheetFilterTarget,
    col: number,
    criterion: WorksheetFilterCriterion,
  ) => (
    useSpreadsheetStore.getState().setFilterTargetColumnCriterion(target, col, criterion)
  ), []);

  const clearFilterColumn = useCallback((col: number) => (
    useSpreadsheetStore.getState().clearFilterColumn(col)
  ), []);

  const clearFilterTargetColumn = useCallback((target: WorksheetFilterTarget, col: number) => (
    useSpreadsheetStore.getState().clearFilterTargetColumn(target, col)
  ), []);

  return useMemo(() => ({
    clearFilterColumn,
    clearFilterTargetColumn,
    setFilterColumnCriterion,
    setFilterTargetColumnCriterion,
    sortFilterRangeByColor,
    sortFilterRangeByColumn,
    sortFilterTargetByColor,
    sortFilterTargetByColumn,
  }), [
    clearFilterColumn,
    clearFilterTargetColumn,
    setFilterColumnCriterion,
    setFilterTargetColumnCriterion,
    sortFilterRangeByColor,
    sortFilterRangeByColumn,
    sortFilterTargetByColor,
    sortFilterTargetByColumn,
  ]);
}
