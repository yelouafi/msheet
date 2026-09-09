import { normalizeBounds } from "@msheet/core/bounds";
import { ownData, type Immutable } from "@msheet/core/owned-data";
import type { SelectionState } from "@msheet/core/types";
import type { WorkbookSnapshot, WorkbookCellShiftAvailability } from "@msheet/workbook-runtime";
import type { WorkbookSessionSnapshot } from "./workbook-session";

export type WorkbookCellShiftSelectionCommand = {
  readonly kind: "session.shiftSelectionCells";
  readonly axis: "row" | "column";
  readonly operation: "insert" | "delete";
};

/** Capture the selected rectangle, or active cell for a disjoint selection.
 * Completion keeps the edited rectangle selected; workbook owns all shifts. */
export function prepareWorkbookCellShiftSelection(workbook: WorkbookSnapshot, sheetId: string,
  selection: Immutable<SelectionState>, input: WorkbookCellShiftSelectionCommand) {
  const reject = (message: string) => ({status: "rejected" as const, code: "invalidSelectionCellShift", message});
  if (!["row", "column"].includes(input.axis) || !["insert", "delete"].includes(input.operation)) return reject("Unknown cell shift operation.");
  const sheet = workbook.sheets.find(sheet => sheet.id === sheetId && sheet.visibility === "visible");
  if (!sheet) return reject("The selected worksheet is no longer available.");
  const bounds = normalizeBounds(selection.ranges.length === 1 ? selection.ranges[0] : {start: selection.activeCell, end: selection.activeCell});
  if (bounds.bottomRight.row >= sheet.rows || bounds.bottomRight.col >= sheet.columns) return reject("The selected cells are no longer available.");
  const range = {start: bounds.topLeft, end: bounds.bottomRight};
  return {status: "prepared" as const, command: {kind: "range.shiftCells" as const, sheetId, range, axis: input.axis, operation: input.operation},
    target: {activeSheetId: sheetId, selection: {activeCell: range.start, ranges: [range]}}};
}

export interface WorkbookCellShiftAvailabilityReadModel {
  readonly status: "checking" | "ready";
  readonly results: readonly {
    readonly axis: "row" | "column";
    readonly operation: "insert" | "delete";
    readonly availability: WorkbookCellShiftAvailability;
  }[];
}

export function getWorkbookCellShiftReadModel(snapshot: WorkbookSessionSnapshot) {
  const sheet = snapshot.workbook.sheet(snapshot.activeSheetId), checked = snapshot.cellShiftAvailability;
  const options = (["insert", "delete"] as const).flatMap(operation => (["row", "column"] as const).map(axis => {
    const permission = axis === "row" ? operation === "insert" ? "insertRows" : "deleteRows" : operation === "insert" ? "insertColumns" : "deleteColumns";
    const checkable = !snapshot.editing && (!sheet.protection || sheet.protection.permissions[permission]);
    const availability = checked?.results.find(result => result.axis === axis && result.operation === operation)?.availability;
    return {axis, operation, checkable, enabled: checkable && checked?.status === "ready" && availability?.status === "available",
      ...(availability?.status === "unavailable" ? {reason: {code: availability.code, message: availability.message}} : {}),
      command: {kind: "session.shiftSelectionCells" as const, axis, operation}};
  }));
  return ownData({status: checked?.status ?? "unchecked", canCheck: options.some(option => option.checkable),
    retryable: options.some(option => option.reason?.code === "cellShiftPlanningFailed"), options});
}
