import {coalesceSelectionRanges} from "@msheet/core/selection";
import {doBoundsIntersect, normalizeBounds} from "@msheet/core/bounds";
import {ownData} from "@msheet/core/owned-data";
import type {CellRange} from "@msheet/core/types";
import {CalculationLimitError} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
export interface WorkbookTrimWhitespaceCommand {
  readonly kind: "session.trimWhitespace";
  readonly sheetId: string;
  readonly ranges: readonly CellRange[];
  readonly expectedRevision: number;
}
const MAX_CELLS = 100_000;
export function getWorkbookTrimWhitespaceReadModel(snapshot: WorkbookSessionSnapshot) {
  let selectedCellCount = 0, errorCode: "editing" | "sourceTooLarge" | "structuredRange" | null = snapshot.editing ? "editing" : null;
  let ranges: CellRange[] = [];
  if (!errorCode) {
    try {
      let work = 0;
      ranges = coalesceSelectionRanges(snapshot.selection.ranges, {charge(units) {work += units; if (work > MAX_CELLS) throw new RangeError("Selection limit");}});
      for (const range of ranges) {
        const bounds = normalizeBounds(range);
        selectedCellCount += (bounds.bottomRight.row - bounds.topLeft.row + 1) * (bounds.bottomRight.col - bounds.topLeft.col + 1);
        if (selectedCellCount > MAX_CELLS) {errorCode = "sourceTooLarge"; break;}
      }
      if (!errorCode && snapshot.workbook.pivotReports().some(report => report.sheetId === snapshot.activeSheetId && report.range
        && ranges.some(range => doBoundsIntersect(normalizeBounds(range), normalizeBounds(report.range!))))) errorCode = "structuredRange";
    } catch (error) {if (error instanceof CalculationLimitError || error instanceof RangeError) errorCode = "sourceTooLarge"; else throw error;}
  }
  return ownData({enabled: !errorCode && ranges.length > 0, selectedCellCount, errorCode,
    command: !errorCode && ranges.length ? {kind: "session.trimWhitespace" as const, sheetId: snapshot.activeSheetId, ranges, expectedRevision: snapshot.workbook.revision} : null});
}
