import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import {getWorkbookOutlineSelectionOptions} from "./workbook-outline";
import {normalizeBounds} from "@msheet/core/bounds";
import {ownData, type Immutable} from "@msheet/core/owned-data";
import type {SelectionState} from "@msheet/core/types";
import type {WorkbookSnapshot} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookAxisVisibilityOptions} from "./workbook-axis-visibility";

export type WorkbookSpliceSelectionCommand = {
  readonly kind: "session.spliceSelection";
  readonly axis: "row" | "column";
  readonly operation: "insertBefore" | "insertAfter" | "delete";
};

function selectedBounds(selection: Immutable<SelectionState>) {
  return normalizeBounds(selection.ranges.length === 1 ? selection.ranges[0]
    : {start: selection.activeCell, end: selection.activeCell});
}

/** Structural commands use the single selected rectangle, or the active cell
 * for a disjoint selection. Completion selects the inserted/replacement band;
 * workbook owns moving every durable owner and reference through the splice. */
export function prepareWorkbookSpliceSelection(workbook: WorkbookSnapshot, sheetId: string,
  selection: Immutable<SelectionState>, input: WorkbookSpliceSelectionCommand) {
  const reject = (message: string) => ({status: "rejected" as const, code: "invalidSelectionSplice", message});
  if (!["row", "column"].includes(input.axis) || !["insertBefore", "insertAfter", "delete"].includes(input.operation))
    return reject("Unknown row or column operation.");
  const sheet = workbook.sheets.find(sheet => sheet.id === sheetId && sheet.visibility === "visible");
  if (!sheet) return reject("The selected worksheet is no longer available.");
  const bounds = selectedBounds(selection), key = input.axis === "row" ? "row" : "col";
  if (bounds.bottomRight.row >= sheet.rows || bounds.bottomRight.col >= sheet.columns)
    return reject("The selected cells are no longer available.");
  const count = bounds.bottomRight[key] - bounds.topLeft[key] + 1;
  const index = input.operation === "insertAfter" ? bounds.bottomRight[key] + 1 : bounds.topLeft[key];
  const size = input.axis === "row" ? sheet.rows : sheet.columns;
  if (index >= size || !Number.isSafeInteger(index + count)) return reject("The insertion or deletion must start within the worksheet axis.");
  const wholeAxis = input.axis === "row" ? bounds.topLeft.col === 0 && bounds.bottomRight.col === sheet.columns - 1
    : bounds.topLeft.row === 0 && bounds.bottomRight.row === sheet.rows - 1;
  const limit = input.operation === "delete" ? size : input.axis === "row" ? MAX_ROWS : MAX_COLS;
  const start = {...bounds.topLeft, [key]: Math.min(index, limit - 1)};
  const end = {...bounds.bottomRight, [key]: Math.min(index + count - 1, limit - 1)};
  const active = {...selection.activeCell, [key]: start[key]};
  const range = input.operation === "insertAfter" && !wholeAxis ? {start: active, end: active} : {start, end};
  return {status: "prepared" as const,
    command: {kind: "sheet.spliceAxis" as const, sheetId, axis: input.axis,
      operation: input.operation === "delete" ? "delete" as const : "insert" as const, index, count},
    target: {activeSheetId: sheetId, selection: {activeCell: range.start, ranges: [range]}}};
}

export function getWorkbookStructuralReadModel(snapshot: WorkbookSessionSnapshot) {
  const sheet = snapshot.workbook.sheet(snapshot.activeSheetId), bounds = selectedBounds(snapshot.selection);
  return ownData({axes: (["row", "column"] as const).map(axis => {
    const count = axis === "row" ? bounds.bottomRight.row - bounds.topLeft.row + 1 : bounds.bottomRight.col - bounds.topLeft.col + 1;
    const splices = (["insertBefore", "insertAfter", "delete"] as const).map(operation => {
      const permission = axis === "row" ? operation === "delete" ? "deleteRows" : "insertRows"
        : operation === "delete" ? "deleteColumns" : "insertColumns";
      return {operation, enabled: !snapshot.editing && (!sheet.protection || sheet.protection.permissions[permission])
        && prepareWorkbookSpliceSelection(snapshot.workbook, snapshot.activeSheetId, snapshot.selection,
          {kind: "session.spliceSelection", axis, operation}).status === "prepared",
        command: {kind: "session.spliceSelection" as const, axis, operation}};
    });
    return {axis, count, options: [...splices, ...getWorkbookAxisVisibilityOptions(snapshot, axis), ...getWorkbookOutlineSelectionOptions(snapshot, axis)]};
  })});
}
