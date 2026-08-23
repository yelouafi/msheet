import { cloneConditionalFormatRule } from "@msheet/conditional-formatting";
import type {
  CellRange,
  ConditionalFormatPivotScope,
  ConditionalFormatRule,
} from "@msheet/core/types";
import type { SpreadsheetDocumentState } from "../document-state";
import type { PivotTabularLayoutCell } from "./layout";
import type { PivotTableId, PivotTableResultState } from "./report";

export function createPivotConditionalFormatScope(
  pivotTableId: PivotTableId,
  cell: PivotTabularLayoutCell,
): ConditionalFormatPivotScope | null {
  const measureId = cell.coordinates?.measureId;
  return measureId
    ? { kind: "pivotTableValues", pivotTableId, measureId }
    : null;
}

export function createPivotConditionalFormatRanges(
  state: PivotTableResultState | undefined,
  measureId: string,
): CellRange[] {
  if (!state?.layout || !state.region) return [];
  const rowsByColumn = new Map<number, number[]>();
  for (const cell of state.layout.cells) {
    if (cell.coordinates?.measureId !== measureId) continue;
    const row = state.region.anchor.row + cell.offset.row;
    const col = state.region.anchor.col + cell.offset.col;
    const rows = rowsByColumn.get(col) ?? [];
    rows.push(row);
    rowsByColumn.set(col, rows);
  }

  const ranges: CellRange[] = [];
  for (const [col, unorderedRows] of [...rowsByColumn].sort((a, b) => a[0] - b[0])) {
    const rows = [...new Set(unorderedRows)].sort((a, b) => a - b);
    let start = rows[0];
    let end = rows[0];
    if (start === undefined || end === undefined) continue;
    for (let index = 1; index < rows.length; index += 1) {
      const row = rows[index]!;
      if (row === end + 1) {
        end = row;
        continue;
      }
      ranges.push({
        start: { row: start, col },
        end: { row: end, col },
      });
      start = row;
      end = row;
    }
    ranges.push({
      start: { row: start, col },
      end: { row: end, col },
    });
  }
  return ranges;
}

export function duplicatePivotConditionalFormatRules(
  document: SpreadsheetDocumentState,
  sourcePivotTableId: PivotTableId,
  targetPivotTableId: PivotTableId,
  targetResultState: PivotTableResultState,
  ruleIds: readonly string[],
): ConditionalFormatRule[] {
  const sourceRules = Object.values(document.sheets)
    .flatMap((sheet) => sheet.conditionalFormats ?? [])
    .filter((rule) => rule.scope?.pivotTableId === sourcePivotTableId);
  if (sourceRules.length !== ruleIds.length) {
    throw new Error("Pivot conditional-format id plan does not match its source rules.");
  }
  return sourceRules.map((rule, index) => {
    const duplicateRule = cloneConditionalFormatRule(rule);
    duplicateRule.id = ruleIds[index]!;
    duplicateRule.scope = {
      kind: "pivotTableValues",
      pivotTableId: targetPivotTableId,
      measureId: rule.scope!.measureId,
    };
    duplicateRule.ranges = createPivotConditionalFormatRanges(
      targetResultState,
      duplicateRule.scope.measureId,
    );
    return duplicateRule;
  });
}

export function countPivotConditionalFormatRules(
  document: SpreadsheetDocumentState,
  pivotTableId: PivotTableId,
): number {
  return Object.values(document.sheets).reduce((count, sheet) => (
    count + (sheet.conditionalFormats ?? []).filter(
      (rule) => rule.scope?.pivotTableId === pivotTableId,
    ).length
  ), 0);
}

export function setConditionalFormatRules(
  sheet: SpreadsheetDocumentState["sheets"][string],
  rules: readonly ConditionalFormatRule[],
): void {
  if (rules.length === 0) {
    delete sheet.conditionalFormats;
    return;
  }
  sheet.conditionalFormats = rules.map((rule, priority) => ({
    ...rule,
    priority,
  }));
}
