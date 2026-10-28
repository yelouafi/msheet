import {ownData} from "@msheet/core/owned-data";
import {doBoundsIntersect, normalizeBounds} from "@msheet/core/bounds";
import {resolveFormulaDialect} from "@msheet/formula/dialect";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {formatConditionalFormatRanges, parseConditionalFormatRangeText} from "./conditional-format-ranges";

type ConditionalFormatDefinition = Extract<WorkbookCommand, {kind: "conditionalFormat.create"}>["definition"];

/** Rule management and drafts use one captured worksheet and selection.
 * Commands retain that ownership if the user subsequently navigates elsewhere. */
export function getWorkbookConditionalFormatReadModel(snapshot: WorkbookSessionSnapshot) {
  const {workbook, activeSheetId: sheetId, selection} = snapshot, sheet = workbook.sheet(sheetId);
  const enabled = !snapshot.editing && !sheet.protection;
  const rangeSeparator = resolveFormulaDialect(workbook.settings).argumentSeparator;
  const ranges = selection.ranges.map(range => {
    const bounds = normalizeBounds(range);
    return {start: bounds.topLeft, end: bounds.bottomRight};
  });
  const rules = [...(sheet.conditionalFormats ?? [])].sort((left, right) => left.priority - right.priority);
  const intersects = (rule: typeof rules[number]) => rule.ranges.some(range =>
    ranges.some(selected => doBoundsIntersect(normalizeBounds(range), normalizeBounds(selected))));
  const order = rules.map(rule => rule.id);
  const move = (index: number, offset: number): Extract<WorkbookCommand, {kind: "conditionalFormat.reorder"}> | null => {
    const destination = index + offset;
    if (destination < 0 || destination >= order.length) return null;
    const ruleIds = [...order];
    [ruleIds[index], ruleIds[destination]] = [ruleIds[destination], ruleIds[index]];
    return {kind: "conditionalFormat.reorder", sheetId, ruleIds};
  };
  return ownData({
    sheetId, enabled, ranges, rangeSeparator, selectionRangeText: formatConditionalFormatRanges(ranges, rangeSeparator),
    pivotScopeOption: getWorkbookConditionalFormatPivotScopeReadModel(snapshot, {sheetId, cell: selection.activeCell}),
    customColors: workbook.customColors, formatSettings: workbook.settings,
    rules: rules.map((rule, index) => ({
      rule, intersectsSelection: intersects(rule), rangeText: formatConditionalFormatRanges(rule.ranges, rangeSeparator),
      duplicateCommand: {kind: "conditionalFormat.duplicate" as const, sheetId, ruleId: rule.id},
      removeCommand: {kind: "conditionalFormat.remove" as const, sheetId, ruleIds: [rule.id]},
      moveUpCommand: move(index, -1), moveDownCommand: move(index, 1),
    })),
    clearAll: {enabled: enabled && rules.length > 0,
      command: {kind: "conditionalFormat.remove" as const, sheetId, ruleIds: order}},
    clearSelected: {enabled: enabled && rules.some(intersects),
      command: {kind: "conditionalFormat.clearRanges" as const, sheetId, ranges}},
  });
}

/** Parsing remains semantic and bounded by the captured active worksheet. */
export function parseWorkbookConditionalFormatRanges(snapshot: WorkbookSessionSnapshot, text: string) {
  const sheet = snapshot.workbook.sheet(snapshot.activeSheetId);
  const separator = resolveFormulaDialect(snapshot.workbook.settings).argumentSeparator;
  const ranges = parseConditionalFormatRangeText(text, separator, {rows: sheet.rows, cols: sheet.columns});
  return ranges ? ownData(ranges) : null;
}

export function createWorkbookConditionalFormatCommand(snapshot: WorkbookSessionSnapshot,
  definition: Omit<ConditionalFormatDefinition, "ranges"> & {readonly ranges?: ConditionalFormatDefinition["ranges"]},
  ruleId?: string) {
  const ranges = definition.ranges ?? getWorkbookConditionalFormatReadModel(snapshot).ranges;
  return ownData(ruleId === undefined
    ? {kind: "conditionalFormat.create" as const, position: "first" as const, sheetId: snapshot.activeSheetId, definition: {...definition, ranges}}
    : {kind: "conditionalFormat.update" as const, sheetId: snapshot.activeSheetId, ruleId, definition: {...definition, ranges}});
}

export function getWorkbookConditionalFormatFormulaReadModel(snapshot: WorkbookSessionSnapshot, input: string,
  source: "authored" | "draft" = "draft") {
  return snapshot.workbook.conditionalFormatFormulaInput(input, source);
}

/** Cross-sheet labels belong to the session presentation model. */
export function getWorkbookConditionalFormatPivotScopeReadModel(snapshot: WorkbookSessionSnapshot, query: Parameters<WorkbookSessionSnapshot["workbook"]["conditionalFormatPivotScope"]>[0]) {
  const scope = snapshot.workbook.conditionalFormatPivotScope(query);
  if (!scope) return null;
  const pivot = snapshot.workbook.pivotReports().find(pivot => pivot.id === scope.scope.pivotTableId)!;
  const sheet = snapshot.workbook.sheets.find(sheet => sheet.id === pivot.sheetId)!;
  return ownData({...scope, pivotTableName: `${sheet.name}!${scope.pivotTableName}`});
}
