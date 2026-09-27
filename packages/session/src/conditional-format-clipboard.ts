import type { DeepReadonly } from "@msheet/core/readonly";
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
import type { FormulaFunctionRegistryReadView } from "@msheet/formula/function-registry";
import {
  rewriteFormulaReferencesForMove,
  translateFormulaReferences,
  type MoveFormulaReferenceOptions,
} from "@msheet/formula-language";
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
  sheet: DeepReadonly<Worksheet>,
  selection: SelectionState,
  functionRegistry?: FormulaFunctionRegistryReadView,
): ConditionalFormatRule[] {
  const selectionBounds = selection.ranges.map((range) => normalizeBounds(range));
  if (selectionBounds.length === 0) return [];

  const clipboardBounds = getSelectionBounds(selection);
  return normalizeConditionalFormatRules(
    // The normalizer is pure and returns owned rule clones.
    sheet.conditionalFormats as ConditionalFormatRule[],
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
  formulaReferenceMoves: readonly MoveFormulaReferenceOptions[] = [],
): ConditionalFormatFormulaOperand {
  const translated = translateFormulaReferences(operand.formula, rowOffset, colOffset);
  return {
    kind: "formula",
    formula: formulaReferenceMoves.reduce((formula, move) => (
      rewriteFormulaReferencesForMove(formula, move)
    ), translated),
  };
}

function translateConditionalFormatNumberOperand(
  operand: ConditionalFormatNumberOperand,
  rowOffset: number,
  colOffset: number,
  formulaReferenceMoves: readonly MoveFormulaReferenceOptions[] = [],
): ConditionalFormatNumberOperand {
  return isConditionalFormatFormulaOperand(operand)
    ? translateConditionalFormatFormulaOperand(
        operand,
        rowOffset,
        colOffset,
        formulaReferenceMoves,
      )
    : operand;
}

function translateConditionalFormatTextOperand(
  operand: ConditionalFormatTextOperand,
  rowOffset: number,
  colOffset: number,
  formulaReferenceMoves: readonly MoveFormulaReferenceOptions[] = [],
): ConditionalFormatTextOperand {
  return isConditionalFormatFormulaOperand(operand)
    ? translateConditionalFormatFormulaOperand(
        operand,
        rowOffset,
        colOffset,
        formulaReferenceMoves,
      )
    : operand;
}

function translateConditionalFormatColorScaleStop<T extends ConditionalFormatColorScaleStop | ConditionalFormatDataBarStop>(
  stop: T | undefined,
  rowOffset: number,
  colOffset: number,
  formulaReferenceMoves: readonly MoveFormulaReferenceOptions[] = [],
): T | undefined {
  if (!stop || stop.type !== "formula") return stop;
  return {
    type: "formula",
    value: translateConditionalFormatFormulaOperand(
      stop.value,
      rowOffset,
      colOffset,
      formulaReferenceMoves,
    ),
  } as T;
}

function translateConditionalFormatIconSetThreshold(
  threshold: ConditionalFormatIconSetThreshold,
  rowOffset: number,
  colOffset: number,
  formulaReferenceMoves: readonly MoveFormulaReferenceOptions[] = [],
): ConditionalFormatIconSetThreshold {
  if (typeof threshold.value === "number") return threshold;
  return {
    ...threshold,
    value: translateConditionalFormatFormulaOperand(
      threshold.value,
      rowOffset,
      colOffset,
      formulaReferenceMoves,
    ),
  } as ConditionalFormatIconSetThreshold;
}

function translateConditionalFormatCondition(
  condition: ConditionalFormatCondition,
  rowOffset: number,
  colOffset: number,
  formulaReferenceMoves: readonly MoveFormulaReferenceOptions[] = [],
): ConditionalFormatCondition {
  switch (condition.type) {
    case "cellValue":
      if (condition.operator === "between" || condition.operator === "notBetween") {
        return {
          type: "cellValue",
          operator: condition.operator,
          value: translateConditionalFormatNumberOperand(
            condition.value,
            rowOffset,
            colOffset,
            formulaReferenceMoves,
          ),
          value2: translateConditionalFormatNumberOperand(
            condition.value2,
            rowOffset,
            colOffset,
            formulaReferenceMoves,
          ),
        };
      }
      return {
        type: "cellValue",
        operator: condition.operator,
        value: translateConditionalFormatNumberOperand(
          condition.value,
          rowOffset,
          colOffset,
          formulaReferenceMoves,
        ),
      };
    case "text":
      return {
        type: "text",
        operator: condition.operator,
        value: translateConditionalFormatTextOperand(
          condition.value,
          rowOffset,
          colOffset,
          formulaReferenceMoves,
        ),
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
          ? { min: translateConditionalFormatColorScaleStop(
              condition.min,
              rowOffset,
              colOffset,
              formulaReferenceMoves,
            ) }
          : {}),
        ...(condition.midColor ? { midColor: condition.midColor } : {}),
        ...(condition.mid
          ? { mid: translateConditionalFormatColorScaleStop(
              condition.mid,
              rowOffset,
              colOffset,
              formulaReferenceMoves,
            ) }
          : {}),
        maxColor: condition.maxColor,
        ...(condition.max
          ? { max: translateConditionalFormatColorScaleStop(
              condition.max,
              rowOffset,
              colOffset,
              formulaReferenceMoves,
            ) }
          : {}),
      };
    case "dataBar":
      return {
        type: "dataBar",
        color: condition.color,
        ...(condition.negativeColor ? { negativeColor: condition.negativeColor } : {}),
        ...(condition.axisColor ? { axisColor: condition.axisColor } : {}),
        ...(condition.min
          ? { min: translateConditionalFormatColorScaleStop(
              condition.min,
              rowOffset,
              colOffset,
              formulaReferenceMoves,
            ) }
          : {}),
        ...(condition.max
          ? { max: translateConditionalFormatColorScaleStop(
              condition.max,
              rowOffset,
              colOffset,
              formulaReferenceMoves,
            ) }
          : {}),
        ...(condition.showValue === false ? { showValue: false } : {}),
      };
    case "iconSet":
      return {
        type: "iconSet",
        iconSet: condition.iconSet,
        thresholds: [
          translateConditionalFormatIconSetThreshold(
            condition.thresholds[0],
            rowOffset,
            colOffset,
            formulaReferenceMoves,
          ),
          translateConditionalFormatIconSetThreshold(
            condition.thresholds[1],
            rowOffset,
            colOffset,
            formulaReferenceMoves,
          ),
        ],
        ...(condition.reverse ? { reverse: true } : {}),
        ...(condition.showValue === false ? { showValue: false } : {}),
      };
    case "formula":
      return {
        type: "formula",
        formula: translateConditionalFormatFormulaOperand(
          { kind: "formula", formula: condition.formula },
          rowOffset,
          colOffset,
          formulaReferenceMoves,
        ).formula,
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
            value: translateConditionalFormatNumberOperand(
              condition.value,
              rowOffset,
              colOffset,
              formulaReferenceMoves,
            ),
          };
      }
  }
}

export function buildConditionalFormatPastePlan(
  clipboard: SpreadsheetClipboard,
  clipboardMode: "copy" | "cut",
  targetAnchor: CellCoord,
  options: ClipboardRangeTransformOptions = {},
  cutMoveSheets?: { source: string; target: string },
  precedingFormulaReferenceMoves: readonly MoveFormulaReferenceOptions[] = [],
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
    const shiftedCondition = translateConditionalFormatCondition(
      rule.condition,
      0,
      0,
      precedingFormulaReferenceMoves,
    );
    const cutMove = clipboardMode === "cut" && cutMoveSheets
      ? {
          sourceSheetName: cutMoveSheets.source,
          targetSheetName: cutMoveSheets.target,
          referenceHostSheetName: cutMoveSheets.source,
          outputHostSheetName: cutMoveSheets.target,
          sourceStart: clipboard.bounds.topLeft,
          sourceEnd: clipboard.bounds.bottomRight,
          targetStart: targetAnchor,
        } satisfies MoveFormulaReferenceOptions
      : null;
    return [{
      ranges,
      ...(rule.stopIfTrue ? { stopIfTrue: true as const } : {}),
      condition: clipboardMode === "copy"
        ? translateConditionalFormatCondition(
            shiftedCondition,
            formulaRowOffset,
            formulaColOffset,
          )
        : cutMove
          ? translateConditionalFormatCondition(shiftedCondition, 0, 0, [cutMove])
          : cloneConditionalFormatRule({ ...rule, condition: shiftedCondition }).condition,
      format: cloneCellFormat(rule.format) ?? {},
    }];
  });

  return {
    sourceRanges,
    targetRanges,
    rules,
  };
}

function isConditionalFormatFormulaOperand(
  operand: unknown,
): operand is ConditionalFormatFormulaOperand {
  return (
    typeof operand === "object"
    && operand !== null
    && (operand as { kind?: unknown }).kind === "formula"
    && typeof (operand as { formula?: unknown }).formula === "string"
  );
}
