import { getNamedRangeStorageKey, getVisibleNamedRanges } from "@msheet/core/named-ranges";
import { coordToLabel } from "@msheet/core/cell-address";
import { ownData, type Immutable } from "@msheet/core/owned-data";
import type { CellRange, SelectionRange } from "@msheet/core/types";
import type { WorkbookSnapshot } from "@msheet/workbook-runtime";
import { formatWorkbookWholeReference } from "./workbook-reference-pick";
import type { WorkbookSessionSnapshot } from "./workbook-session";

export function getWorkbookGoToReadModel(snapshot: WorkbookSessionSnapshot) {
  return ownData({namedRangeNames: getVisibleNamedRanges(snapshot.workbook.namedRanges, snapshot.activeSheetId)
    .map(name => name.name).sort((left, right) => left.localeCompare(right)), recentTargets: snapshot.recentGoToTargets});
}

/** Canonical navigation labels preserve named targets and compact whole axes. */
export function getWorkbookGoToTargetLabel(workbook: WorkbookSnapshot, hostSheetId: string, input: string,
  target: {readonly sheetId: string; readonly range: Immutable<CellRange>; readonly whole?: SelectionRange["whole"]}) {
  const text = input.trim().replace(/^=/, "").trim();
  const named = workbook.namedRanges[getNamedRangeStorageKey(text, {kind: "worksheet", sheetId: hostSheetId})]
    ?? workbook.namedRanges[getNamedRangeStorageKey(text)];
  if (named) return named.name;
  const sheet = workbook.sheets.find(sheet => sheet.id === target.sheetId)!;
  const {start, end} = target.range;
  let label = formatWorkbookWholeReference(workbook, {ownerSheetId: target.sheetId, sheetId: target.sheetId, start, end, whole: target.whole})
    ?? (start.row === end.row && start.col === end.col ? coordToLabel(start) : `${coordToLabel(start)}:${coordToLabel(end)}`);
  if (text.includes("!")) {
    const name = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheet.name) ? sheet.name : `'${sheet.name.replace(/'/g, "''")}'`;
    label = `${name}!${label}`;
  }
  return label;
}
