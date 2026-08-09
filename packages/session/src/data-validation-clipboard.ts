import { normalizeBounds } from "@msheet/core/bounds";
import { getSelectionBounds } from "@msheet/core/selection";
import type {
  CellCoord,
  DataValidationRule,
  SelectionRange,
  SelectionState,
  Worksheet,
} from "@msheet/core/types";
import {
  cloneDataValidationRule,
  normalizeDataValidationRules,
  type SpreadsheetEngine,
} from "@msheet/workbook";
import type { SpreadsheetClipboard } from "./clipboard";
import {
  boundsToSelectionRange,
  intersectRectBounds,
  offsetRange,
} from "./conditional-format-ranges";

export interface DataValidationPastePlan {
  sourceRanges: SelectionRange[];
  targetRanges: SelectionRange[];
  rules: DataValidationRule[];
}

function getAbsoluteClipboardRanges(
  clipboard: SpreadsheetClipboard,
  anchor: CellCoord,
): SelectionRange[] {
  if (clipboard.ranges?.length) {
    return clipboard.ranges.map((range) => offsetRange(range, anchor.row, anchor.col));
  }

  const rows = clipboard.bounds.bottomRight.row - clipboard.bounds.topLeft.row;
  const cols = clipboard.bounds.bottomRight.col - clipboard.bounds.topLeft.col;
  return [{
    start: { ...anchor },
    end: {
      row: anchor.row + rows,
      col: anchor.col + cols,
    },
  }];
}

export function getClipboardDataValidationRules(
  sheet: Worksheet,
  selection: SelectionState,
): DataValidationRule[] {
  const selectionBounds = selection.ranges.map((range) => normalizeBounds(range));
  if (selectionBounds.length === 0) return [];

  const clipboardBounds = getSelectionBounds(selection);
  return (normalizeDataValidationRules(sheet.dataValidationRules) ?? [])
    .map((rule) => {
      const ranges: SelectionRange[] = [];
      for (const ruleRange of rule.ranges) {
        const ruleBounds = normalizeBounds(ruleRange);
        for (const selectedBounds of selectionBounds) {
          const intersection = intersectRectBounds(ruleBounds, selectedBounds);
          if (!intersection) continue;
          ranges.push(boundsToSelectionRange(
            intersection,
            -clipboardBounds.topLeft.row,
            -clipboardBounds.topLeft.col,
          ));
        }
      }

      if (ranges.length === 0) return null;
      return {
        ...cloneDataValidationRule(rule),
        ranges,
      };
    })
    .filter((rule): rule is DataValidationRule => rule !== null);
}

export function buildDataValidationPastePlan(
  clipboard: SpreadsheetClipboard,
  clipboardMode: "copy" | "cut",
  targetAnchor: CellCoord,
): DataValidationPastePlan {
  const sourceRanges = clipboardMode === "cut"
    ? getAbsoluteClipboardRanges(clipboard, clipboard.bounds.topLeft)
    : [];
  const targetRanges = getAbsoluteClipboardRanges(clipboard, targetAnchor);
  const rules = (clipboard.dataValidationRules ?? []).map((rule) => ({
    ...cloneDataValidationRule(rule),
    ranges: rule.ranges.map((range) => offsetRange(range, targetAnchor.row, targetAnchor.col)),
  }));

  return { sourceRanges, targetRanges, rules };
}

function addDataValidationRule(
  engine: SpreadsheetEngine,
  sheetId: string,
  rule: DataValidationRule,
): void {
  const shared = {
    ranges: rule.ranges,
    invalidBehavior: rule.invalidBehavior,
    allowBlank: rule.allowBlank,
    inputMessage: rule.inputMessage,
    errorMessage: rule.errorMessage,
  };

  switch (rule.condition.kind) {
    case "list":
      engine.addListDataValidationRule(sheetId, {
        ...shared,
        source: rule.condition.source,
      });
      return;
    case "boolean":
      engine.addBooleanDataValidationRule(sheetId, {
        ...shared,
        presentation: rule.presentation,
      });
      return;
    case "number":
      engine.addNumericDataValidationRule(sheetId, {
        ...shared,
        mode: rule.condition.mode,
        operator: rule.condition.operator,
        operand: rule.condition.operand,
        ...(rule.condition.operand2 !== undefined
          ? { operand2: rule.condition.operand2 }
          : {}),
      });
      return;
    default: {
      const unsupportedCondition: never = rule.condition;
      return unsupportedCondition;
    }
  }
}

export function pasteDataValidationRules(
  engine: SpreadsheetEngine,
  clipboard: SpreadsheetClipboard,
  clipboardMode: "copy" | "cut",
  targetSheetId: string,
  targetAnchors: CellCoord[],
): void {
  const plans = targetAnchors.map((targetAnchor) => (
    buildDataValidationPastePlan(clipboard, clipboardMode, targetAnchor)
  ));
  const sourceRanges = clipboardMode === "cut"
    ? plans[0]?.sourceRanges ?? []
    : [];
  const targetRanges = plans.flatMap((plan) => plan.targetRanges);
  const rules = plans.flatMap((plan) => plan.rules);

  if (sourceRanges.length > 0) {
    engine.clearDataValidationRules(clipboard.sourceSheetId, sourceRanges);
  }
  if (targetRanges.length > 0) {
    engine.clearDataValidationRules(targetSheetId, targetRanges);
  }
  for (const rule of rules) {
    addDataValidationRule(engine, targetSheetId, rule);
  }
}
