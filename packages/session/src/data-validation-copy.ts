import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import { getSelectionBounds } from "@msheet/core/selection";
import type {
  CellCoord,
  DataValidationOperand,
  DataValidationRule,
  SelectionRange,
  SelectionState,
  Worksheet,
} from "@msheet/core/types";
import {
  rewriteFormulaReferencesForMove,
  translateFormulaReferences,
} from "@msheet/formula-language";
import {
  cloneDataValidationRule,
  normalizeDataValidationRules,
  type SpreadsheetEngine,
} from "@msheet/workbook";
import {
  boundsToSelectionRange,
  intersectRectBounds,
  offsetRange,
} from "./conditional-format-ranges";

export interface DataValidationCopyPlan {
  targetRanges: SelectionRange[];
  rules: DataValidationRule[];
}

function translateDataValidationOperand(
  operand: DataValidationOperand,
  rowOffset: number,
  colOffset: number,
  moveOptions?: Parameters<typeof rewriteFormulaReferencesForMove>[1],
): DataValidationOperand {
  if (operand.kind !== "formula") return { ...operand };
  const translated = translateFormulaReferences(operand.formula, rowOffset, colOffset);
  return {
    kind: "formula",
    formula: moveOptions
      ? rewriteFormulaReferencesForMove(translated, moveOptions)
      : translated,
  };
}

export function reanchorDataValidationRule(
  rule: DataValidationRule,
  nextAnchor: CellCoord,
  rowOffset: number,
  colOffset: number,
  moveOptions?: Parameters<typeof rewriteFormulaReferencesForMove>[1],
): DataValidationRule {
  if (
    (rule.condition.kind !== "number" && rule.condition.kind !== "customFormula")
    || !rule.condition.formulaAnchor
  ) {
    return cloneDataValidationRule(rule);
  }
  if (rule.condition.kind === "customFormula") {
    const translated = translateFormulaReferences(
      rule.condition.formula,
      rowOffset,
      colOffset,
    );
    return {
      ...cloneDataValidationRule(rule),
      condition: {
        ...rule.condition,
        formula: moveOptions
          ? rewriteFormulaReferencesForMove(translated, moveOptions)
          : translated,
        formulaAnchor: { ...nextAnchor },
      },
    };
  }
  return {
    ...cloneDataValidationRule(rule),
    condition: {
      ...rule.condition,
      operand: translateDataValidationOperand(
        rule.condition.operand,
        rowOffset,
        colOffset,
        moveOptions,
      ),
      ...(rule.condition.operand2
        ? {
            operand2: translateDataValidationOperand(
              rule.condition.operand2,
              rowOffset,
              colOffset,
              moveOptions,
            ),
          }
        : {}),
      formulaAnchor: { ...nextAnchor },
    },
  };
}

/**
 * Captures the portion of each rule covered by a selection. Ranges and formula
 * anchors are made relative to the selection bounds so the result can be used
 * by rich clipboard, autofill, or another rule-copy command without carrying
 * any clipboard/session state.
 */
export function captureDataValidationRules(
  sheet: Worksheet,
  selection: SelectionState,
): DataValidationRule[] {
  const selectionBounds = selection.ranges.map((range) => normalizeBounds(range));
  if (selectionBounds.length === 0) return [];

  const captureBounds = getSelectionBounds(selection);
  return (normalizeDataValidationRules(sheet.dataValidationRules) ?? [])
    .map((rule) => {
      const ranges: SelectionRange[] = [];
      let capturedAnchor: CellCoord | null = null;
      for (const ruleRange of rule.ranges) {
        const ruleBounds = normalizeBounds(ruleRange);
        for (const selectedBounds of selectionBounds) {
          const intersection = intersectRectBounds(ruleBounds, selectedBounds);
          if (!intersection) continue;
          capturedAnchor ??= { ...intersection.topLeft };
          ranges.push(boundsToSelectionRange(
            intersection,
            -captureBounds.topLeft.row,
            -captureBounds.topLeft.col,
          ));
        }
      }

      if (ranges.length === 0) return null;
      const cloned = (
        rule.condition.kind === "number"
        || rule.condition.kind === "customFormula"
      ) && rule.condition.formulaAnchor
        ? reanchorDataValidationRule(
            rule,
            {
              row: capturedAnchor!.row - captureBounds.topLeft.row,
              col: capturedAnchor!.col - captureBounds.topLeft.col,
            },
            capturedAnchor!.row - rule.condition.formulaAnchor.row,
            capturedAnchor!.col - rule.condition.formulaAnchor.col,
          )
        : cloneDataValidationRule(rule);
      return {
        ...cloned,
        ranges,
      };
    })
    .filter((rule): rule is DataValidationRule => rule !== null);
}

function offsetAndClipRange(
  range: SelectionRange,
  targetAnchor: CellCoord,
  targetClip?: RectBounds,
): SelectionRange | null {
  const offset = offsetRange(range, targetAnchor.row, targetAnchor.col);
  if (!targetClip) return offset;
  const intersection = intersectRectBounds(normalizeBounds(offset), targetClip);
  return intersection ? boundsToSelectionRange(intersection) : null;
}

/**
 * Copies one captured validation tile to an absolute target anchor. When a
 * partial tile is clipped (notably upward/leftward autofill), formula rules are
 * reanchored to the first surviving target cell so anchors always remain valid.
 */
export function buildDataValidationCopyPlan(
  rules: readonly DataValidationRule[],
  sourceBounds: RectBounds,
  targetAnchor: CellCoord,
  targetClip?: RectBounds,
): DataValidationCopyPlan {
  const sourceRows = sourceBounds.bottomRight.row - sourceBounds.topLeft.row;
  const sourceCols = sourceBounds.bottomRight.col - sourceBounds.topLeft.col;
  const footprint = normalizeBounds({
    start: targetAnchor,
    end: {
      row: targetAnchor.row + sourceRows,
      col: targetAnchor.col + sourceCols,
    },
  });
  const clippedFootprint = targetClip
    ? intersectRectBounds(footprint, targetClip)
    : footprint;
  const targetRanges = clippedFootprint
    ? [boundsToSelectionRange(clippedFootprint)]
    : [];

  const copiedRules = rules.flatMap((rule) => {
    const ranges = rule.ranges.flatMap((range) => {
      const copied = offsetAndClipRange(range, targetAnchor, targetClip);
      return copied ? [copied] : [];
    });
    if (ranges.length === 0) return [];

    const relativeFormulaAnchor = (
      rule.condition.kind === "number"
      || rule.condition.kind === "customFormula"
    )
      ? rule.condition.formulaAnchor
      : undefined;
    const cloned = relativeFormulaAnchor
      ? (() => {
          const nextAnchor = normalizeBounds(ranges[0]!).topLeft;
          const capturedAnchor = {
            row: sourceBounds.topLeft.row + relativeFormulaAnchor.row,
            col: sourceBounds.topLeft.col + relativeFormulaAnchor.col,
          };
          return reanchorDataValidationRule(
            rule,
            nextAnchor,
            nextAnchor.row - capturedAnchor.row,
            nextAnchor.col - capturedAnchor.col,
          );
        })()
      : cloneDataValidationRule(rule);
    return [{ ...cloned, ranges }];
  });

  return { targetRanges, rules: copiedRules };
}

/** Builds every repeating validation tile that intersects an autofill extension. */
export function buildTiledDataValidationCopyPlan(
  rules: readonly DataValidationRule[],
  sourceBounds: RectBounds,
  targetBounds: RectBounds,
): DataValidationCopyPlan {
  const sourceRows = sourceBounds.bottomRight.row - sourceBounds.topLeft.row + 1;
  const sourceCols = sourceBounds.bottomRight.col - sourceBounds.topLeft.col + 1;
  const firstTileRow = Math.floor(
    (targetBounds.topLeft.row - sourceBounds.topLeft.row) / sourceRows,
  );
  const lastTileRow = Math.floor(
    (targetBounds.bottomRight.row - sourceBounds.topLeft.row) / sourceRows,
  );
  const firstTileCol = Math.floor(
    (targetBounds.topLeft.col - sourceBounds.topLeft.col) / sourceCols,
  );
  const lastTileCol = Math.floor(
    (targetBounds.bottomRight.col - sourceBounds.topLeft.col) / sourceCols,
  );

  const copiedRules: DataValidationRule[] = [];
  for (let tileRow = firstTileRow; tileRow <= lastTileRow; tileRow += 1) {
    for (let tileCol = firstTileCol; tileCol <= lastTileCol; tileCol += 1) {
      const tile = buildDataValidationCopyPlan(
        rules,
        sourceBounds,
        {
          row: sourceBounds.topLeft.row + (tileRow * sourceRows),
          col: sourceBounds.topLeft.col + (tileCol * sourceCols),
        },
        targetBounds,
      );
      copiedRules.push(...tile.rules);
    }
  }

  return {
    targetRanges: [boundsToSelectionRange(targetBounds)],
    rules: copiedRules,
  };
}

export function addDataValidationRule(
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
        ...(rule.condition.formulaAnchor
          ? { formulaAnchor: rule.condition.formulaAnchor }
          : {}),
        ...(rule.condition.operand2 !== undefined
          ? { operand2: rule.condition.operand2 }
          : {}),
      });
      return;
    case "customFormula":
      engine.addCustomFormulaDataValidationRule(sheetId, {
        ...shared,
        formula: rule.condition.formula,
        formulaAnchor: rule.condition.formulaAnchor,
      });
      return;
    default: {
      const unsupportedCondition: never = rule.condition;
      return unsupportedCondition;
    }
  }
}

export function replaceDataValidationRules(
  engine: SpreadsheetEngine,
  sheetId: string,
  plan: DataValidationCopyPlan,
): void {
  if (plan.targetRanges.length > 0) {
    engine.clearDataValidationRules(sheetId, plan.targetRanges);
  }
  for (const rule of plan.rules) {
    addDataValidationRule(engine, sheetId, rule);
  }
}
