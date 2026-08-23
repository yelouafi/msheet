import { isNumericValue, numericEquals } from "@msheet/core/numeric";
import type {
  CellData,
  CellFormat,
  CellValue,
} from "@msheet/core/types";
import {
  areWorkbookCellFormatsEqual,
  areWorkbookCellsEqual,
  cloneWorkbookCell,
  type WorkbookReadView,
} from "@msheet/workbook";

export function cloneCellData(
  cell: WorkbookReadView<CellData> | undefined,
): CellData | undefined {
  return cell ? cloneWorkbookCell(cell) : undefined;
}

export function areCellValuesEqual(left: CellValue, right: CellValue): boolean {
  if (left === right) return true;
  if (isNumericValue(left) && isNumericValue(right)) return numericEquals(left, right);
  return false;
}

export function areCellFormatsEqual(left?: CellFormat, right?: CellFormat): boolean {
  return areWorkbookCellFormatsEqual(left, right);
}

export function areCellDataEqual(
  left: WorkbookReadView<CellData> | undefined,
  right: WorkbookReadView<CellData> | undefined,
): boolean {
  return areWorkbookCellsEqual(left, right);
}

export function getStableCellData(
  previous: WorkbookReadView<CellData> | undefined,
  next: WorkbookReadView<CellData> | undefined,
): WorkbookReadView<CellData> | undefined {
  return areWorkbookCellsEqual(previous, next)
    ? previous
    : next ? cloneWorkbookCell(next) : undefined;
}
