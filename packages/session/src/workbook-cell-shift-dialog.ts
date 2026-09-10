import {ownData} from "@msheet/core/owned-data";
import {normalizeBounds} from "@msheet/core/bounds";
import {coordToLabel} from "@msheet/core/cell-address";
import {getWorkbookCellShiftReadModel, type WorkbookCellShiftSelectionCommand} from "./workbook-cell-shift-selection";
import {getWorkbookStructuralReadModel, type WorkbookSpliceSelectionCommand} from "./workbook-splice-selection";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export type WorkbookCellShiftDialogOptionId = "right" | "down" | "left" | "up" | "entireRow" | "entireColumn";
export function getWorkbookCellShiftDialogReadModel(snapshot: WorkbookSessionSnapshot, mode: "insert" | "delete") {
  const selected = snapshot.selection.ranges.length === 1 ? snapshot.selection.ranges[0]
    : {start: snapshot.selection.activeCell, end: snapshot.selection.activeCell};
  const bounds = normalizeBounds(selected), range = {start: bounds.topLeft, end: bounds.bottomRight};
  const shifts = getWorkbookCellShiftReadModel(snapshot), structural = getWorkbookStructuralReadModel(snapshot);
  const options: {id: WorkbookCellShiftDialogOptionId; enabled: boolean; command: WorkbookCellShiftSelectionCommand | WorkbookSpliceSelectionCommand}[] = [];
  for (const axis of ["column", "row"] as const) {
    const option = shifts.options.find(option => option.axis === axis && option.operation === mode)!;
    const id = axis === "column" ? mode === "insert" ? "right" : "left" : mode === "insert" ? "down" : "up";
    options.push({id, enabled: option.enabled, command: option.command});
  }
  for (const axis of structural.axes) {
    const option = axis.options.find(option => option.command.kind === "session.spliceSelection"
      && option.command.operation === (mode === "insert" ? "insertBefore" : "delete"))!;
    if (option.command.kind === "session.spliceSelection") options.push({id: axis.axis === "row" ? "entireRow" : "entireColumn",
      enabled: shifts.targetEditable && option.enabled, command: option.command});
  }
  const wide = range.end.col - range.start.col > range.end.row - range.start.row;
  const preferred = mode === "insert" ? wide ? "down" : "right" : wide ? "up" : "left";
  const defaultOptionId = options.find(option => option.id === preferred && option.enabled)?.id
    ?? options.find(option => option.enabled)?.id ?? preferred;
  const start = coordToLabel(range.start), end = coordToLabel(range.end);
  return ownData({mode, range, rangeLabel: start === end ? start : `${start}:${end}`, defaultOptionId,
    enabled: options.some(option => option.enabled), options,
    preparation: {status: shifts.status, canCheck: shifts.canCheck, retryable: shifts.retryable}});
}
