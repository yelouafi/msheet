import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import {getWorkbookOutlineSelectionOptions} from "./workbook-outline";
import {normalizeBounds} from "@msheet/core/bounds";
import {ownData, type Immutable} from "@msheet/core/owned-data";
import type {SelectionState} from "@msheet/core/types";
import type {WorkbookSnapshot} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookAxisVisibilityOptions} from "./workbook-axis-visibility";
import {getWholeAxisSelection} from "./workbook-selection-axes";
import {isWorkbookCellShiftTargetEditable} from "./workbook-cell-shift-selection";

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
  if (selection.ranges.length > 1 && input.operation !== "insertAfter"
    && getWholeAxisSelection(selection.ranges)[`${input.axis}s`])
    return prepareWholeAxisAreas(sheetId, sheet, selection, input.axis, input.operation, reject);
  const count = bounds.bottomRight[key] - bounds.topLeft[key] + 1;
  const index = input.operation === "insertAfter" ? bounds.bottomRight[key] + 1 : bounds.topLeft[key];
  const size = input.axis === "row" ? sheet.rows : sheet.columns;
  if (index >= size || !Number.isSafeInteger(index + count)) return reject("The insertion or deletion must start within the worksheet axis.");
  const wholeAxis = getWholeAxisSelection(selection.ranges.length === 1 ? selection.ranges : [])[`${input.axis}s`];
  const limit = input.operation === "delete" ? size : input.axis === "row" ? MAX_ROWS : MAX_COLS;
  const start = {...bounds.topLeft, [key]: Math.min(index, limit - 1)};
  const end = {...bounds.bottomRight, [key]: Math.min(index + count - 1, limit - 1)};
  const active = {...selection.activeCell, [key]: start[key]};
  const range = input.operation === "insertAfter" && !wholeAxis ? {start: active, end: active} : {...(selection.ranges.length === 1 ? selection.ranges[0] : {}), start, end};
  return {status: "prepared" as const,
    command: {kind: "sheet.spliceAxis" as const, sheetId, axis: input.axis,
      operation: input.operation === "delete" ? "delete" as const : "insert" as const, index, count},
    target: {activeSheetId: sheetId, selection: {activeCell: range.start, ranges: [range]}}};
}

/** Several whole rows (or columns) selected apart: one batch splices every area at its original position, as Excel
 * does (probe, Excel 16.114 Mac, 2026-10-22: inserting rows 2 and 5 adds a blank row before each; deleting removes
 * both). Overlapping areas count once. Later areas go first so earlier indices stay valid; the result selects the
 * inserted bands, or the bands that moved into the deleted areas. */
function prepareWholeAxisAreas(sheetId: string, sheet: {readonly rows: number; readonly columns: number},
  selection: Immutable<SelectionState>, axis: "row" | "column", operation: "insertBefore" | "delete",
  reject: (message: string) => {status: "rejected"; code: string; message: string}) {
  const key = axis === "row" ? "row" : "col", size = axis === "row" ? sheet.rows : sheet.columns;
  const spans = selection.ranges.map(normalizeBounds).map(area => ({start: area.topLeft[key], end: area.bottomRight[key]}))
    .sort((left, right) => left.start - right.start);
  const areas: {start: number; end: number}[] = [];
  for (const span of spans) {
    const last = areas.at(-1);
    if (last && span.start <= last.end) last.end = Math.max(last.end, span.end);
    else areas.push({...span});
  }
  if (areas.some(area => area.end >= size)) return reject("The selected cells are no longer available.");
  const limit = operation === "delete" ? size : axis === "row" ? MAX_ROWS : MAX_COLS;
  const commands = areas.map(area => ({kind: "sheet.spliceAxis" as const, sheetId, axis,
    operation: operation === "delete" ? "delete" as const : "insert" as const, index: area.start, count: area.end - area.start + 1})).reverse();
  let shift = 0, active = -1;
  const bands: {start: number; end: number}[] = [];
  for (const area of areas) {
    const count = area.end - area.start + 1, start = Math.min(area.start + shift, limit - 1);
    const band = {start, end: Math.min(start + count - 1, limit - 1)}, last = bands.at(-1);
    if (selection.activeCell[key] >= area.start && selection.activeCell[key] <= area.end) active = start;
    // Bands that close up after a delete land on the same position: keep one.
    if (last && band.start <= last.end) last.end = Math.max(last.end, band.end); else bands.push(band);
    shift += operation === "delete" ? -count : count;
  }
  const across = axis === "row" ? sheet.columns - 1 : sheet.rows - 1;
  const ranges = bands.map(band => axis === "row" ? {whole: "rows" as const, start: {row: band.start, col: 0}, end: {row: band.end, col: across}}
    : {whole: "columns" as const, start: {row: 0, col: band.start}, end: {row: across, col: band.end}});
  return {status: "prepared" as const, command: {kind: "workbook.batch" as const, commands},
    target: {activeSheetId: sheetId, selection: {activeCell: {...selection.activeCell, [key]: active >= 0 ? active : bands[0].start}, ranges}}};
}

export function getWorkbookStructuralReadModel(snapshot: WorkbookSessionSnapshot) {
  const sheet = snapshot.workbook.sheet(snapshot.activeSheetId), bounds = selectedBounds(snapshot.selection);
  const whole = getWholeAxisSelection(snapshot.selection.ranges);
  return ownData({axes: (["row", "column"] as const).map(axis => {
    const count = axis === "row" ? bounds.bottomRight.row - bounds.topLeft.row + 1 : bounds.bottomRight.col - bounds.topLeft.col + 1;
    const splices = (["insertBefore", "insertAfter", "delete"] as const).map(operation => {
      const permission = axis === "row" ? operation === "delete" ? "deleteRows" : "insertRows"
        : operation === "delete" ? "deleteColumns" : "insertColumns";
      // The areas this splice acts on hold no generated PivotTable: the same rule as Insert/Delete cells' direct path.
      const areas = snapshot.selection.ranges.length > 1 && operation !== "insertAfter" && whole[`${axis}s`]
        ? snapshot.selection.ranges.map(normalizeBounds) : [bounds];
      return {operation, enabled: !snapshot.editing && (!sheet.protection || sheet.protection.permissions[permission])
        && isWorkbookCellShiftTargetEditable(snapshot, areas)
        && prepareWorkbookSpliceSelection(snapshot.workbook, snapshot.activeSheetId, snapshot.selection,
          {kind: "session.spliceSelection", axis, operation}).status === "prepared",
        command: {kind: "session.spliceSelection" as const, axis, operation}};
    });
    return {axis, count, options: [...splices, ...getWorkbookAxisVisibilityOptions(snapshot, axis), ...getWorkbookOutlineSelectionOptions(snapshot, axis)]};
  })});
}
