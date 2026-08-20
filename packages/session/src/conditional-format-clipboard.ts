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
  ConditionalFormatIconSetThreshold,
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
import { isSpreadsheetClipboardCellBlank } from "./clipboard";
import {
  boundsToSelectionRange,
  intersectRectBounds,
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

export interface ClipboardRangeTransformOptions {
  skipBlanks?: boolean;
  transpose?: boolean;
}

function transformRelativeCoord(
  coord: CellCoord,
  targetAnchor: CellCoord,
  transpose: boolean,
): CellCoord {
  return {
    row: targetAnchor.row + (transpose ? coord.col : coord.row),
    col: targetAnchor.col + (transpose ? coord.row : coord.col),
  };
}

export function transformClipboardRelativeRanges(
  clipboard: SpreadsheetClipboard,
  ranges: readonly SelectionRange[],
  targetAnchor: CellCoord,
  options: ClipboardRangeTransformOptions = {},
): SelectionRange[] {
  const transformed: SelectionRange[] = [];
  for (const range of ranges) {
    const bounds = normalizeBounds(range);
    if (options.skipBlanks) {
      for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
        for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
          if (isSpreadsheetClipboardCellBlank(clipboard.cells[`${row},${col}`])) continue;
          const target = transformRelativeCoord(
            { row, col },
            targetAnchor,
            options.transpose ?? false,
          );
          transformed.push({ start: target, end: { ...target } });
        }
      }
      continue;
    }

    const start = transformRelativeCoord(
      bounds.topLeft,
      targetAnchor,
      options.transpose ?? false,
    );
    const end = transformRelativeCoord(
      bounds.bottomRight,
      targetAnchor,
      options.transpose ?? false,
    );
    transformed.push({
      start: {
        row: Math.min(start.row, end.row),
        col: Math.min(start.col, end.col),
      },
      end: {
        row: Math.max(start.row, end.row),
        col: Math.max(start.col, end.col),
      },
    });
  }
  return transformed;
}

function getRelativeClipboardCoverageRanges(
  clipboard: SpreadsheetClipboard,
): SelectionRange[] {
  if (clipboard.ranges?.length) return clipboard.ranges;
  const rows = clipboard.bounds.bottomRight.row - clipboard.bounds.topLeft.row;
  const cols = clipboard.bounds.bottomRight.col - clipboard.bounds.topLeft.col;
  return [{
    start: { row: 0, col: 0 },
    end: { row: rows, col: cols },
  }];
}

function getAbsoluteClipboardRanges(
  clipboard: SpreadsheetClipboard,
  anchor: CellCoord,
  options: ClipboardRangeTransformOptions = {},
): SelectionRange[] {
  return transformClipboardRelativeRanges(
    clipboard,
    getRelativeClipboardCoverageRanges(clipboard),
    anchor,
    options,
  );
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
      let clippedAnchor: CellCoord | null = null;
      for (const ruleRange of rule.ranges) {
        const ruleBounds = normalizeBounds(ruleRange);
        for (const selectedBounds of selectionBounds) {
          const intersection = intersectRectBounds(ruleBounds, selectedBounds);
          if (!intersection) continue;
          clippedAnchor ??= { ...intersection.topLeft };
          ranges.push(boundsToSelectionRange(
            intersection,
            -clipboardBounds.topLeft.row,
            -clipboardBounds.topLeft.col,
          ));
        }
      }

      if (ranges.length === 0 || !clippedAnchor) return null;
      const originalAnchor = normalizeBounds(rule.ranges[0] ?? {
        start: clippedAnchor,
        end: clippedAnchor,
      }).topLeft;
      const clonedRule = cloneConditionalFormatRule(rule);
      return {
        ...clonedRule,
        ranges,
        condition: translateConditionalFormatCondition(
          clonedRule.condition,
          clippedAnchor.row - originalAnchor.row,
          clippedAnchor.col - originalAnchor.col,
        ),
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

function translateConditionalFormatIconSetThreshold(
  threshold: ConditionalFormatIconSetThreshold,
  rowOffset: number,
  colOffset: number,
): ConditionalFormatIconSetThreshold {
  if (typeof threshold.value === "number") return threshold;
  return {
    ...threshold,
    value: translateConditionalFormatFormulaOperand(threshold.value, rowOffset, colOffset),
  } as ConditionalFormatIconSetThreshold;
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
    case "iconSet":
      return {
        type: "iconSet",
        iconSet: condition.iconSet,
        thresholds: [
          translateConditionalFormatIconSetThreshold(condition.thresholds[0], rowOffset, colOffset),
          translateConditionalFormatIconSetThreshold(condition.thresholds[1], rowOffset, colOffset),
        ],
        ...(condition.reverse ? { reverse: true } : {}),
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
  options: ClipboardRangeTransformOptions = {},
): ConditionalFormatPastePlan {
  const sourceRanges = clipboardMode === "cut"
    ? getAbsoluteClipboardRanges(clipboard, clipboard.bounds.topLeft)
    : [];
  const targetRanges = getAbsoluteClipboardRanges(clipboard, targetAnchor, options);

  const rules = (clipboard.conditionalFormats ?? []).slice().reverse().flatMap((rule) => {
    const ranges = transformClipboardRelativeRanges(
      clipboard,
      rule.ranges,
      targetAnchor,
      options,
    );
    if (ranges.length === 0) return [];
    const sourceRelativeAnchor = normalizeBounds(rule.ranges[0] ?? {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    }).topLeft;
    const targetFormulaAnchor = normalizeBounds(ranges[0]).topLeft;
    const formulaRowOffset = targetFormulaAnchor.row
      - (clipboard.bounds.topLeft.row + sourceRelativeAnchor.row);
    const formulaColOffset = targetFormulaAnchor.col
      - (clipboard.bounds.topLeft.col + sourceRelativeAnchor.col);
    return [{
      ranges,
      ...(rule.stopIfTrue ? { stopIfTrue: true as const } : {}),
      condition: clipboardMode === "copy"
        ? translateConditionalFormatCondition(rule.condition, formulaRowOffset, formulaColOffset)
        : cloneConditionalFormatRule(rule).condition,
      format: cloneCellFormat(rule.format) ?? {},
    }];
  });

  return {
    sourceRanges,
    targetRanges,
    rules,
  };
}
