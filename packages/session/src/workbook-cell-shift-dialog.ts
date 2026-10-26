import {ownData} from "@msheet/core/owned-data";
import {normalizeBounds} from "@msheet/core/bounds";
import {coordToLabel} from "@msheet/core/cell-address";
import {getWorkbookCellShiftReadModel, isWorkbookCellShiftTargetEditable, type WorkbookCellShiftSelectionCommand} from "./workbook-cell-shift-selection";
import {getWholeAxisSelection} from "./workbook-selection-axes";
import {getWorkbookStructuralReadModel, type WorkbookSpliceSelectionCommand} from "./workbook-splice-selection";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export type WorkbookCellShiftDialogOptionId = "right" | "down" | "left" | "up" | "entireRow" | "entireColumn";
export function getWorkbookCellShiftDialogReadModel(snapshot: WorkbookSessionSnapshot, mode: "insert" | "delete") {
  const selected = snapshot.selection.ranges.length === 1 ? snapshot.selection.ranges[0]
    : {start: snapshot.selection.activeCell, end: snapshot.selection.activeCell};
  const bounds = normalizeBounds(selected), range = {start: bounds.topLeft, end: bounds.bottomRight};
  const shifts = getWorkbookCellShiftReadModel(snapshot), structural = getWorkbookStructuralReadModel(snapshot);
  // Whole rows or whole columns (also several apart) have no shift to choose: Excel inserts or deletes them at once
  // (probe, Excel 16.114 Mac, 2026-10-22). The whole sheet is both and still asks.
  const whole = getWholeAxisSelection(snapshot.selection.ranges, snapshot.workbook.sheet(snapshot.activeSheetId));
  const directId = whole.rows === whole.columns ? null : whole.rows ? "entireRow" as const : "entireColumn" as const;
  const wholeEditable = directId ? isWorkbookCellShiftTargetEditable(snapshot, snapshot.selection.ranges.map(normalizeBounds)) : shifts.targetEditable;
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
      enabled: wholeEditable && option.enabled, command: option.command});
  }
  const wide = range.end.col - range.start.col > range.end.row - range.start.row;
  const preferred = mode === "insert" ? wide ? "down" : "right" : wide ? "up" : "left";
  const defaultOptionId = options.find(option => option.id === preferred && option.enabled)?.id
    ?? options.find(option => option.enabled)?.id ?? preferred;
  const start = coordToLabel(range.start), end = coordToLabel(range.end);
  const direct = directId ? options.find(option => option.id === directId)! : null;
  return ownData({mode, range, rangeLabel: start === end ? start : `${start}:${end}`, defaultOptionId,
    /** `direct`: run this option without the dialog (same command and undo entry as choosing it); `choose`: ask. */
    answer: direct ? {kind: "direct" as const, option: direct} : {kind: "choose" as const},
    enabled: direct ? direct.enabled : options.some(option => option.enabled), options,
    preparation: {status: shifts.status, canCheck: shifts.canCheck, retryable: shifts.retryable}});
}
