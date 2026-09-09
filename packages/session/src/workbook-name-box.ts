import { ownData } from "@msheet/core/owned-data";
import { coordToLabel } from "@msheet/core/cell-address";
import { getSelectionBounds } from "@msheet/core/selection";
import {
  getVisibleNamedRanges,
  isValidNamedRangeName,
  getNamedRangeStorageKey,
} from "@msheet/core/named-ranges";
import { resolveWorkbookReferenceInput } from "./workbook-reference-input";
import { areBoundsEqual, normalizeBounds } from "@msheet/core/bounds";
import { CalculationLimitError } from "@msheet/workbook-runtime";
import type { WorkbookSessionSnapshot } from "./workbook-session";

/** Names only label exact single rectangles. Computed and disjoint references
 * must not borrow placeholder coordinates from stored name metadata. */
export function getWorkbookNameBoxReadModel(snapshot: WorkbookSessionSnapshot) {
  const single = snapshot.selection.ranges.length === 1, bounds = getSelectionBounds(snapshot.selection);
  const start = coordToLabel(bounds.topLeft), end = coordToLabel(bounds.bottomRight);
  const activeCellLabel = coordToLabel(snapshot.selection.activeCell);
  const selectionLabel = single ? start === end ? start : `${start}:${end}` : activeCellLabel;
  let name: string | null = null, limitReached = false;
  if (single) for (const candidate of getVisibleNamedRanges(snapshot.workbook.namedRanges, snapshot.activeSheetId)) {
    try {
      const reference = snapshot.workbook.staticNamedReference(snapshot.activeSheetId, candidate.name);
      if (reference.status === "resolved" && reference.areas.length === 1 && reference.areas[0].sheetId === snapshot.activeSheetId
        && areBoundsEqual(bounds, normalizeBounds(reference.areas[0].range))) {name = candidate.name; break;}
    } catch (error) {
      if (error instanceof CalculationLimitError) {limitReached = true; break;}
      throw error;
    }
  }
  return ownData({activeCellLabel, selectionLabel, label: name ?? selectionLabel, name,
    hasSingleRange: single, enabled: !snapshot.editing, limitReached});
}

export function prepareWorkbookNameBoxSubmission(snapshot: WorkbookSessionSnapshot, value: string) {
  if (typeof value !== "string") return ownData({kind: "rejected" as const, code: "invalidReference"});
  const target = value.trim();
  if (!target || target === getWorkbookNameBoxReadModel(snapshot).label) return ownData({kind: "noop" as const});
  const resolved = resolveWorkbookReferenceInput(snapshot.workbook, snapshot.activeSheetId, target);
  if (resolved.ok) return ownData({kind: "navigate" as const, reference: target});
  if ((resolved.code !== "unknownName" && resolved.code !== "invalidReference") || !isValidNamedRangeName(target) || snapshot.selection.ranges.length !== 1)
    return ownData({kind: "rejected" as const, code: resolved.code});
  const names = snapshot.workbook.namedRanges;
  if (names[getNamedRangeStorageKey(target)] || names[getNamedRangeStorageKey(target, {kind: "worksheet", sheetId: snapshot.activeSheetId})])
    return ownData({kind: "rejected" as const, code: "nameAlreadyExists"});
  const bounds = getSelectionBounds(snapshot.selection), range = {start: bounds.topLeft, end: bounds.bottomRight};
  try {
    const source = snapshot.workbook.pivotResultForRange(snapshot.activeSheetId, range);
    const command = source ? {kind: "name.setPivotResult" as const, name: target, pivotId: source.pivotTableId}
      : {kind: "name.setRange" as const, name: target, sheetId: snapshot.activeSheetId, start: range.start, end: range.end};
    return ownData({kind: "define" as const, command});
  } catch (error) {
    if (error instanceof CalculationLimitError) return ownData({kind: "rejected" as const, code: "calculationLimit"});
    throw error;
  }
}

export type WorkbookNameBoxCommitResult = {readonly ok: true; readonly mode: "noop" | "goTo" | "defineNamedRange"}
  | {readonly ok: false; readonly code: string};
