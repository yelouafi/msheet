import {ownData} from "@msheet/core/owned-data";
import {doBoundsIntersect, normalizeBounds} from "@msheet/core/bounds";
import {resolveFormulaDialect} from "@msheet/formula/dialect";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {formatConditionalFormatRanges} from "./conditional-format-ranges";

type Definition = Extract<WorkbookCommand, {kind: "dataValidation.create"}>["definition"];

/** Selection semantics and captured commands for validation rule management.
 * No cell enumeration is needed, including for whole-column selections. */
export function getWorkbookDataValidationReadModel(snapshot: WorkbookSessionSnapshot) {
  const {workbook, activeSheetId: sheetId, selection} = snapshot, sheet = workbook.sheet(sheetId);
  const enabled = !snapshot.editing && !sheet.protection;
  const ranges = selection.ranges.map(range => {
    const bounds = normalizeBounds(range);
    return {start: bounds.topLeft, end: bounds.bottomRight};
  });
  const allRules = sheet.dataValidationRules ?? [];
  const intersects = (rule: typeof allRules[number]) => rule.ranges.some(range =>
    ranges.some(selected => doBoundsIntersect(normalizeBounds(range), normalizeBounds(selected))));
  const active = normalizeBounds({start: selection.activeCell, end: selection.activeCell});
  // Later rules take precedence when authored validation coverage overlaps.
  const activeRule = [...allRules].reverse().find(rule => rule.ranges.some(range => doBoundsIntersect(normalizeBounds(range), active))) ?? null;
  const rules = allRules.filter(intersects);
  return ownData({sheetId, enabled, activeCell: selection.activeCell, activeRule, rules, ranges,
    selectionRangeText: formatConditionalFormatRanges(ranges, resolveFormulaDialect(workbook.settings).argumentSeparator),
    clearSelected: {enabled: enabled && rules.length > 0,
      command: {kind: "dataValidation.clearRanges" as const, sheetId, ranges}},
  });
}

export function createWorkbookDataValidationCommand(snapshot: WorkbookSessionSnapshot,
  definition: Omit<Definition, "ranges"> & {readonly ranges?: Definition["ranges"]}, ruleId?: string) {
  const ranges = definition.ranges ?? getWorkbookDataValidationReadModel(snapshot).ranges;
  return ownData(ruleId === undefined
    ? {kind: "dataValidation.create" as const, sheetId: snapshot.activeSheetId, definition: {...definition, ranges}}
    : {kind: "dataValidation.update" as const, sheetId: snapshot.activeSheetId, ruleId, definition: {...definition, ranges}});
}
