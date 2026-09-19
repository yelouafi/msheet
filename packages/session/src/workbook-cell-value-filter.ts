import {normalizeBounds} from "@msheet/core/bounds";
import type {CellRange, WorksheetFilterValue} from "@msheet/core/types";
import {CalculationLimitError} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";

/** Resolve the selected value and region in spreadsheet terms, before UI dispatch. */
export function getWorkbookCellValueFilterCommand(snapshot: WorkbookSessionSnapshot) {
  const {workbook, activeSheetId: sheetId, selection} = snapshot, sheet = workbook.sheet(sheetId), cell = selection.activeCell;
  if (snapshot.editing || sheet.protection) return null;
  const bodyRange = (range: CellRange | null | undefined) => {
    if (!range) return null;
    const {topLeft: start, bottomRight: end} = normalizeBounds(range);
    return cell.row > start.row && cell.row <= end.row && cell.col >= start.col && cell.col <= end.col ? range : null;
  };
  let range = selection.ranges.length === 1 ? bodyRange(selection.ranges[0]) : null;
  if (!range) range = Object.values(sheet.filters).find(filter => bodyRange(filter.range))?.range ?? null;
  try {
    range ??= bodyRange(workbook.currentRegion(sheetId, cell)) ?? bodyRange(workbook.usedRange(sheetId));
  } catch (error) {if (error instanceof CalculationLimitError) return null; throw error;}
  if (!range) return null;
  const value = workbook.cell(sheetId, cell)?.value;
  const criterion = value == null || value === "" ? {type: "blank" as const} : {type: "equals" as const, value: getWorkbookFilterValue(value)};
  return {kind: "filter.set" as const, target: {kind: "range" as const, sheetId}, range,
    criteria: {[cell.col]: criterion}};
}

export function getWorkbookFilterValue(value: NonNullable<NonNullable<ReturnType<WorkbookSessionSnapshot["workbook"]["cell"]>>["value"]>): WorksheetFilterValue {
  return typeof value === "object" ? value.kind === "number" ? value.value : value.type : value;
}
