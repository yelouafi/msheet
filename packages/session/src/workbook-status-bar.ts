import {toRuntimeCellRange} from "./workbook-selection-axes";
import { CalculationLimitError } from "@msheet/workbook-runtime";
import { ownData, type Immutable } from "@msheet/core/owned-data";
import type { WorkbookSessionSnapshot } from "./workbook-session";
import type { SpreadsheetStatusBarReadModel } from "./status-bar-summary";
import { summarizeStatusBarCells } from "./status-bar-summary";

/** Derive from one captured session version; no live engine or mutable context. */
export function getWorkbookStatusBarReadModel(snapshot: WorkbookSessionSnapshot): Immutable<SpreadsheetStatusBarReadModel> {
  const mode = snapshot.editing ? "edit" : "ready";
  if (snapshot.selection.ranges.length > 128) return Object.freeze({mode, selection: null, limitReached: true});
  try {
    const cells = snapshot.workbook.nonBlankCells(snapshot.activeSheetId, snapshot.selection.ranges.map(toRuntimeCellRange), 10_000);
    return ownData({mode, selection: summarizeStatusBarCells(cells.map(({row, col, cell}) => ({
      value: cell.value, displayFormat: snapshot.workbook.authoredFormat(snapshot.activeSheetId, {row, col})?.displayFormat,
    })))});
  } catch (error) {
    if (error instanceof CalculationLimitError) return Object.freeze({mode, selection: null, limitReached: true});
    throw error;
  }
}
