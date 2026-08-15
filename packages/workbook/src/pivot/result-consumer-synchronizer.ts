import type { ConditionalFormatRule } from "@msheet/core/types";
import type { SpreadsheetDocumentState } from "../document-state";
import {
  createPivotConditionalFormatRanges,
  setConditionalFormatRules,
} from "./conditional-format-scope";
import type {
  PivotTableId,
  PivotTableResultState,
} from "./report";

/**
 * Synchronizes document consumers whose durable identity points at a PivotTable
 * while their materialized ranges follow the latest published result.
 */
export function synchronizePivotTableResultConsumers(
  document: SpreadsheetDocumentState,
  pivotTableId: PivotTableId,
  resultState: PivotTableResultState | undefined,
  rebuildFormulaPlan: (document: SpreadsheetDocumentState) => void,
): void {
  const pivotTable = document.pivotTables[pivotTableId];
  const targetSheet = pivotTable
    ? document.sheets[pivotTable.sheetId]
    : undefined;
  const movedRules: ConditionalFormatRule[] = [];

  for (const sheet of Object.values(document.sheets)) {
    const nextRules: ConditionalFormatRule[] = [];
    for (const rule of sheet.conditionalFormats ?? []) {
      if (rule.scope?.pivotTableId !== pivotTableId) {
        nextRules.push(rule);
        continue;
      }
      if (!targetSheet) continue;
      const nextRule = {
        ...rule,
        ranges: createPivotConditionalFormatRanges(
          resultState,
          rule.scope.measureId,
        ),
      };
      if (sheet.id === targetSheet.id) {
        nextRules.push(nextRule);
      } else {
        movedRules.push(nextRule);
      }
    }
    setConditionalFormatRules(sheet, nextRules);
  }

  if (targetSheet && movedRules.length > 0) {
    setConditionalFormatRules(targetSheet, [
      ...(targetSheet.conditionalFormats ?? []),
      ...movedRules,
    ]);
  }

  let namedRangesChanged = false;
  for (const [key, namedRange] of Object.entries(document.namedRanges)) {
    if (namedRange.source?.pivotTableId !== pivotTableId) continue;
    if (!pivotTable) {
      delete document.namedRanges[key];
      namedRangesChanged = true;
      continue;
    }
    const region = resultState?.region;
    if (!region) continue;
    if (
      namedRange.sheetId === region.sheetId
      && namedRange.start.row === region.range.start.row
      && namedRange.start.col === region.range.start.col
      && namedRange.end.row === region.range.end.row
      && namedRange.end.col === region.range.end.col
    ) {
      continue;
    }
    document.namedRanges[key] = {
      ...namedRange,
      sheetId: region.sheetId,
      start: { ...region.range.start },
      end: { ...region.range.end },
      source: { ...namedRange.source },
    };
    namedRangesChanged = true;
  }
  if (namedRangesChanged) rebuildFormulaPlan(document);
}
