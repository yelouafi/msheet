import {isCoordInBounds, normalizeBounds} from "@msheet/core/bounds";
import {ownData} from "@msheet/core/owned-data";
import {CalculationLimitError} from "@msheet/workbook-runtime";
import {getWorkbookActivePivotReport} from "./workbook-pivot-editor";
import type {WorkbookSessionSnapshot} from "./workbook-session";
export interface WorkbookPivotSelectionCommand {
  readonly kind: "session.selectPivotRegion"; readonly pivotId: string; readonly sheetId: string;
  readonly expectedRevision: number; readonly target: "report" | "labels" | "values";
}
export function getWorkbookPivotSelectionReadModel(snapshot: WorkbookSessionSnapshot) {
  const report = !snapshot.editing && !snapshot.formatPainter ? getWorkbookActivePivotReport(snapshot) : null;
  if (!report) return null;
  try {
    const options = (["report", "labels", "values"] as const).map(target => ({target,
      enabled: snapshot.workbook.pivotSelectionRanges(report.id, target).length > 0,
      command: {kind: "session.selectPivotRegion", pivotId: report.id, sheetId: report.sheetId,
        expectedRevision: snapshot.workbook.revision, target} satisfies WorkbookPivotSelectionCommand}));
    return ownData({pivotId: report.id, options});
  } catch (error) {if (error instanceof CalculationLimitError) return null; throw error;}
}
export function resolveWorkbookPivotSelection(snapshot: WorkbookSessionSnapshot, command: WorkbookPivotSelectionCommand) {
  if (snapshot.editing || snapshot.formatPainter || command.expectedRevision !== snapshot.workbook.revision || command.sheetId !== snapshot.activeSheetId
    || getWorkbookActivePivotReport(snapshot)?.id !== command.pivotId) return null;
  const ranges = snapshot.workbook.pivotSelectionRanges(command.pivotId, command.target);
  return ranges.length ? ownData({activeCell: ranges.some(range => isCoordInBounds(normalizeBounds(range), snapshot.selection.activeCell))
    ? snapshot.selection.activeCell : ranges[0].start, ranges}) : null;
}
