import { cellKey, spansWholeAxis } from "@msheet/core/cell-address";
import type { SelectionRange, WorksheetFilterCriterion } from "@msheet/core/types";
import type { AuthoredRangeFilter, AuthoredSheet } from "../model/workbook";
import type { CellShift } from "../internal/cell-shift";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import {validateCellShiftRectangularReference} from "./cell-shift-rectangular-reference";
import {prepareFilterSnapshotRows} from "./filter-snapshot-rows";
import { prepareBorderOwnerPositions } from "./structural-borders";

/** Rectangular structural owners cannot be torn across a lane or truncated by
 * insertion. Print rectangles reject partial deletion; editable permission
 * ranges retain their existing coverage projection. */
export function projectCellShiftOwner(range: Immutable<SelectionRange>, shift: CellShift) {
  if (shift.affects(range)) {
    if (shift.laneRelation(range) === "partial") throw new TypeError("Cell shift would split a rectangular owner.");
    if (shift.kind === "insert" && shift.mapCoordinate(range.end) === null)
      throw new TypeError("Cell insertion would discard a rectangular owner.");
  }
  const next = shift.mapRange(range);
  return equalData(range, next) ? range : next && ownData(next);
}

export function prepareCellShiftSheetGeometry(sheet: Immutable<AuthoredSheet>, shift: CellShift, budget: CalculationBudget) {
  const axisSize = shift.axis === "row" ? sheet.gridRows : sheet.gridCols;
  const orthogonalSize = shift.axis === "row" ? sheet.gridCols : sheet.gridRows;
  if (axisSize !== shift.size || shift.orthogonalEnd >= orthogonalSize)
    throw new TypeError("Cell shift does not fit the worksheet.");
  const borderEdges = prepareBorderOwnerPositions(sheet.borderEdges, cell => {
    const next = shift.mapCoordinate(cell);
    if (next === null && shift.kind === "insert") throw new TypeError("Cell insertion would discard a border owner.");
    return next;
  }, budget);
  const merges: Record<string, Immutable<AuthoredSheet["merges"][string]>> = Object.create(null);
  for (const [key, merge] of Object.entries(sheet.merges)) {
    budget.charge("maxCellReads", 1);
    if (key !== cellKey(merge.start.row, merge.start.col)
      || merge.start.row > merge.end.row || merge.start.col > merge.end.col)
      throw new TypeError("Invalid cell shift merge geometry.");
    const next = projectCellShiftOwner(merge, shift);
    if (!next || (next.start.row === next.end.row && next.start.col === next.end.col)) continue;
    const nextKey = cellKey(next.start.row, next.start.col);
    if (Object.hasOwn(merges, nextKey)) throw new TypeError("Cell shift merges share an anchor.");
    budget.charge("maxMaterializedCells", 1);
    merges[nextKey] = next;
  }
  const filters = prepareCellShiftFilters(sheet.filters, shift, budget);
  const projectRanges = (ranges: readonly Immutable<SelectionRange>[]) => {
    const next = [];
    for (const range of ranges) {
      budget.charge("maxCellReads", 1);
      if (shift.kind === "insert" && shift.affects(range)
        && Math.max(range.start[shift.axis], range.end[shift.axis]) >= shift.size - shift.count)
        throw new TypeError("Cell insertion would discard range coverage.");
      const projected = shift.mapRange(range);
      if (projected) {budget.charge("maxMaterializedCells", 1); next.push(projected);}
    }
    return next;
  };
  let printSettings = sheet.printSettings, protection = sheet.protection;
  if (printSettings?.printArea) {
    const printArea = [];
    for (const range of printSettings.printArea) {
      budget.charge("maxCellReads", 1);
      if (spansWholeAxis(range, "row") || spansWholeAxis(range, "col")) {
        budget.charge("maxMaterializedCells", 1); printArea.push(range); continue;
      }
      validateCellShiftRectangularReference(range, shift);
      printArea.push(...projectRanges([range]));
    }
    if (!equalData(printArea, printSettings.printArea)) printSettings = ownData({...printSettings, printArea});
  }
  if (protection?.editableRanges) {
    const editableRanges = [];
    for (const group of protection.editableRanges) {
      budget.charge("maxCellReads", 1);
      const ranges = projectRanges(group.ranges);
      if (!ranges.length) continue;
      budget.charge("maxMaterializedCells", 1);
      editableRanges.push(equalData(ranges, group.ranges) ? group : ownData({...group, ranges}));
    }
    if (!equalData(editableRanges, protection.editableRanges)) protection = ownData({...protection, editableRanges});
  }
  // Whole-axis dimensions, hidden flags, outlines, freeze boundaries, page
  // breaks and repeat titles remain attached to their worksheet axes.
  const next = {...sheet, borderEdges, merges: equalData(merges, sheet.merges) ? sheet.merges : ownData(merges),
    ...(filters === undefined ? {} : {filters}), ...(printSettings === undefined ? {} : {printSettings}),
    ...(protection === undefined ? {} : {protection})};
  return equalData(next, sheet) ? sheet : ownData(next);
}

function prepareCellShiftFilters(current: Immutable<AuthoredSheet["filters"]>, shift: CellShift, budget: CalculationBudget) {
  if (current === undefined) return current;
  const next: Record<string, Immutable<AuthoredRangeFilter>> = Object.create(null);
  for (const [id, filter] of Object.entries(current)) {
    budget.charge("maxCellReads", 1);
    const range = projectCellShiftOwner(filter.range, shift);
    if (!range) continue;
    if (!shift.affects(filter.range)) {next[id] = filter; continue;}
    budget.charge("maxMaterializedCells", 1);
    let criteria = filter.criteria, sort = filter.sort, removedCriterion = false;
    if (shift.axis === "col") {
      const mapped: Record<number, Immutable<WorksheetFilterCriterion>> = Object.create(null);
      for (const [key, criterion] of Object.entries(criteria)) {
        budget.charge("maxCellReads", 1);
        const col = Number(key);
        if (String(col) !== key) throw new TypeError("Invalid cell shift filter column.");
        const destination = shift.mapCoordinate({row: filter.range.start.row, col});
        if (!destination) {removedCriterion = true; continue;}
        budget.charge("maxMaterializedCells", 1);
        mapped[destination.col] = criterion;
      }
      criteria = equalData(criteria, mapped) ? criteria : ownData(mapped);
      if (sort) {
        const destination = shift.mapCoordinate({row: filter.range.start.row, col: sort.col});
        sort = destination ? ownData({...sort, col: destination.col}) : undefined;
      }
    }
    const result = {...filter, range, criteria,
      hasHeaders: filter.hasHeaders && (shift.axis !== "row" || shift.mapCoordinate(filter.range.start) !== null),
      hasTotals: filter.hasTotals && (shift.axis !== "row" || shift.mapCoordinate(filter.range.end) !== null)};
    const hiddenRows = removedCriterion ? ownData({}) : prepareFilterSnapshotRows(filter.hiddenRows,
      {top: range.start.row + Number(result.hasHeaders), bottom: range.end.row - Number(result.hasTotals)}, budget,
      row => shift.axis === "row" ? shift.mapCoordinate({row, col: filter.range.start.col})?.row ?? null : row);
    if (hiddenRows !== undefined) result.hiddenRows = hiddenRows;
    if (sort) result.sort = sort; else delete result.sort;
    next[id] = equalData(result, filter) ? filter : ownData(result);
  }
  return equalData(next, current) ? current : ownData(next);
}
