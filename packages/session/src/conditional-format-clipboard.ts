import { normalizeBounds } from "@msheet/core/bounds";
import { cloneCellFormat } from "@msheet/core/cell-format";
import { getSelectionBounds } from "@msheet/core/selection";
import type {
  CellCoord,
  CellFormat,
  ConditionalFormatColorScaleStop,
  ConditionalFormatCondition,
  ConditionalFormatDataBarStop,
  ConditionalFormatFormulaOperand,
  ConditionalFormatNumberOperand,
  ConditionalFormatRule,
  ConditionalFormatTextOperand,
  SelectionRange,
  SelectionState,
  Worksheet,
} from "@msheet/core/types";
import type { FormulaFunctionRegistry } from "@msheet/formula/function-registry";
import { translateFormulaReferences } from "@msheet/formula-language";
import {
  cloneConditionalFormatRule,
  normalizeConditionalFormatRules,
} from "@msheet/conditional-formatting";
import type { SpreadsheetClipboard } from "./clipboard";
import {
  boundsToSelectionRange,
  intersectRectBounds,
  offsetRange,
} from "./conditional-format-ranges";
import { isConditionalFormatFormulaOperand } from "./conditional-format-validation";

export interface ConditionalFormatPasteRule {
  ranges: SelectionRange[];
  stopIfTrue?: true;
  condition: ConditionalFormatCondition;
  format: CellFormat;
}

export interface ConditionalFormatPastePlan {
  sourceRanges: SelectionRange[];
  targetRanges: SelectionRange[];
  rules: ConditionalFormatPasteRule[];
}

export function getRelativeClipboardRanges(selection: SelectionState): SelectionRange[] {
  const bounds = getSelectionBounds(selection);
  return selection.ranges.map((range) => {
    const normalized = normalizeBounds(range);
    return boundsToSelectionRange(
      normalized,
      -bounds.topLeft.row,
      -bounds.topLeft.col,
    );
  });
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

export function getClipboardConditionalFormatRules(
  sheet: Worksheet,
  selection: SelectionState,
  functionRegistry?: FormulaFunctionRegistry,
): ConditionalFormatRule[] {
  const selectionBounds = selection.ranges.map((range) => normalizeBounds(range));
  if (selectionBounds.length === 0) return [];

  const clipboardBounds = getSelectionBounds(selection);
  return normalizeConditionalFormatRules(
    sheet.conditionalFormats,
    { functionRegistry },
  )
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
        ...cloneConditionalFormatRule(rule),
        ranges,
      };
    })
    .filter((rule): rule is ConditionalFormatRule => rule !== null)
    .map((rule, priority) => ({ ...rule, priority }));
}

function translateConditionalFormatFormulaOperand(
  operand: ConditionalFormatFormulaOperand,
  rowOffset: number,
  colOffset: number,
): ConditionalFormatFormulaOperand {
  return {
    kind: "formula",
    formula: translateFormulaReferences(operand.formula, rowOffset, colOffset),
  };
}

function translateConditionalFormatNumberOperand(
  operand: ConditionalFormatNumberOperand,
  rowOffset: number,
  colOffset: number,
): ConditionalFormatNumberOperand {
  return isConditionalFormatFormulaOperand(operand)
    ? translateConditionalFormatFormulaOperand(operand, rowOffset, colOffset)
    : operand;
}

function translateConditionalFormatTextOperand(
  operand: ConditionalFormatTextOperand,
  rowOffset: number,
  colOffset: number,
): ConditionalFormatTextOperand {
  return isConditionalFormatFormulaOperand(operand)
    ? translateConditionalFormatFormulaOperand(operand, rowOffset, colOffset)
    : operand;
}

function translateConditionalFormatColorScaleStop<T extends ConditionalFormatColorScaleStop | ConditionalFormatDataBarStop>(
  stop: T | undefined,
  rowOffset: number,
  colOffset: number,
): T | undefined {
  if (!stop || stop.type !== "formula") return stop;
  return {
    type: "formula",
    value: translateConditionalFormatFormulaOperand(stop.value, rowOffset, colOffset),
  } as T;
}

function translateConditionalFormatCondition(
  condition: ConditionalFormatCondition,
  rowOffset: number,
  colOffset: number,
): ConditionalFormatCondition {
  switch (condition.type) {
    case "cellValue":
      if (condition.operator === "between" || condition.operator === "notBetween") {
        return {
          type: "cellValue",
          operator: condition.operator,
          value: translateConditionalFormatNumberOperand(condition.value, rowOffset, colOffset),
          value2: translateConditionalFormatNumberOperand(condition.value2, rowOffset, colOffset),
        };
      }
      return {
        type: "cellValue",
        operator: condition.operator,
        value: translateConditionalFormatNumberOperand(condition.value, rowOffset, colOffset),
      };
    case "text":
      return {
        type: "text",
        operator: condition.operator,
        value: translateConditionalFormatTextOperand(condition.value, rowOffset, colOffset),
      };
    case "blank":
    case "error":
    case "duplicateValues":
    case "rankedValues":
    case "averageValues":
      return condition;
    case "colorScale":
      return {
        type: "colorScale",
        minColor: condition.minColor,
        ...(condition.min
          ? { min: translateConditionalFormatColorScaleStop(condition.min, rowOffset, colOffset) }
          : {}),
        ...(condition.midColor ? { midColor: condition.midColor } : {}),
        ...(condition.mid
          ? { mid: translateConditionalFormatColorScaleStop(condition.mid, rowOffset, colOffset) }
          : {}),
        maxColor: condition.maxColor,
        ...(condition.max
          ? { max: translateConditionalFormatColorScaleStop(condition.max, rowOffset, colOffset) }
          : {}),
      };
    case "dataBar":
      return {
        type: "dataBar",
        color: condition.color,
        ...(condition.negativeColor ? { negativeColor: condition.negativeColor } : {}),
        ...(condition.axisColor ? { axisColor: condition.axisColor } : {}),
        ...(condition.min
          ? { min: translateConditionalFormatColorScaleStop(condition.min, rowOffset, colOffset) }
          : {}),
        ...(condition.max
          ? { max: translateConditionalFormatColorScaleStop(condition.max, rowOffset, colOffset) }
          : {}),
        ...(condition.showValue === false ? { showValue: false } : {}),
      };
    case "formula":
      return {
        type: "formula",
        formula: translateFormulaReferences(condition.formula, rowOffset, colOffset),
      };
    case "date":
      switch (condition.operator) {
        case "today":
        case "yesterday":
        case "tomorrow":
        case "last7Days":
        case "lastWeek":
        case "thisWeek":
        case "nextWeek":
        case "lastMonth":
        case "thisMonth":
        case "nextMonth":
          return condition;
        default:
          return {
            type: "date",
            operator: condition.operator,
            value: translateConditionalFormatNumberOperand(condition.value, rowOffset, colOffset),
          };
      }
  }
}

export function buildConditionalFormatPastePlan(
  clipboard: SpreadsheetClipboard,
  clipboardMode: "copy" | "cut",
  targetAnchor: CellCoord,
): ConditionalFormatPastePlan {
  const sourceRanges = clipboardMode === "cut"
    ? getAbsoluteClipboardRanges(clipboard, clipboard.bounds.topLeft)
    : [];
  const targetRanges = getAbsoluteClipboardRanges(clipboard, targetAnchor);
  const formulaRowOffset = clipboardMode === "copy"
    ? targetAnchor.row - clipboard.bounds.topLeft.row
    : 0;
  const formulaColOffset = clipboardMode === "copy"
    ? targetAnchor.col - clipboard.bounds.topLeft.col
    : 0;

  const rules = (clipboard.conditionalFormats ?? []).slice().reverse().map((rule) => ({
    ranges: rule.ranges.map((range) => offsetRange(range, targetAnchor.row, targetAnchor.col)),
    ...(rule.stopIfTrue ? { stopIfTrue: true as const } : {}),
    condition: clipboardMode === "copy"
      ? translateConditionalFormatCondition(rule.condition, formulaRowOffset, formulaColOffset)
      : cloneConditionalFormatRule(rule).condition,
    format: cloneCellFormat(rule.format) ?? {},
  }));

  return {
    sourceRanges,
    targetRanges,
    rules,
  };
}
