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
import {cloneDataValidationRule, normalizeDataValidationRules} from "@msheet/data-validation";
import {type SpreadsheetEngine} from "@msheet/workbook";
import {
  boundsToSelectionRange,
  intersectRectBounds,
  offsetRange,
} from "./conditional-format-ranges";

export interface DataValidationCopyPlan {
  targetRanges: SelectionRange[];
  rules: DataValidationRule[];
}

function mergeRangeBoundsHorizontally(bounds: RectBounds[]): RectBounds[] {
  const sorted = [...bounds].sort((a, b) => (
    a.topLeft.row - b.topLeft.row
    || a.bottomRight.row - b.bottomRight.row
    || a.topLeft.col - b.topLeft.col
    || a.bottomRight.col - b.bottomRight.col
  ));
  const merged: RectBounds[] = [];
  for (const candidate of sorted) {
    const previous = merged[merged.length - 1];
    if (
      previous
      && previous.topLeft.row === candidate.topLeft.row
      && previous.bottomRight.row === candidate.bottomRight.row
      && candidate.topLeft.col <= previous.bottomRight.col + 1
    ) {
      previous.bottomRight.col = Math.max(
        previous.bottomRight.col,
        candidate.bottomRight.col,
      );
      continue;
    }
    merged.push({
      topLeft: { ...candidate.topLeft },
      bottomRight: { ...candidate.bottomRight },
    });
  }
  return merged;
}

function mergeRangeBoundsVertically(bounds: RectBounds[]): RectBounds[] {
  const sorted = [...bounds].sort((a, b) => (
    a.topLeft.col - b.topLeft.col
    || a.bottomRight.col - b.bottomRight.col
    || a.topLeft.row - b.topLeft.row
    || a.bottomRight.row - b.bottomRight.row
  ));
  const merged: RectBounds[] = [];
  for (const candidate of sorted) {
    const previous = merged[merged.length - 1];
    if (
      previous
      && previous.topLeft.col === candidate.topLeft.col
      && previous.bottomRight.col === candidate.bottomRight.col
      && candidate.topLeft.row <= previous.bottomRight.row + 1
    ) {
      previous.bottomRight.row = Math.max(
        previous.bottomRight.row,
        candidate.bottomRight.row,
      );
      continue;
    }
    merged.push({
      topLeft: { ...candidate.topLeft },
      bottomRight: { ...candidate.bottomRight },
    });
  }
  return merged;
}

function coalesceSelectionRanges(ranges: readonly SelectionRange[]): SelectionRange[] {
  let bounds = ranges.map(normalizeBounds);
  while (bounds.length > 1) {
    const previousLength = bounds.length;
    bounds = mergeRangeBoundsVertically(mergeRangeBoundsHorizontally(bounds));
    if (bounds.length === previousLength) break;
  }
  return bounds.map((range) => boundsToSelectionRange(range));
}

function getDataValidationRuleSemantics(
  rule: DataValidationRule,
  cache: WeakMap<DataValidationRule, string>,
): string {
  const cached = cache.get(rule);
  if (cached !== undefined) return cached;
  const serialized = JSON.stringify({
    condition: rule.condition,
    presentation: rule.presentation,
    invalidBehavior: rule.invalidBehavior,
    allowBlank: rule.allowBlank,
    inputMessage: rule.inputMessage,
    errorMessage: rule.errorMessage,
  });
  cache.set(rule, serialized);
  return serialized;
}

export function coalesceDataValidationRules(
  rules: readonly DataValidationRule[],
): DataValidationRule[] {
  const semanticsCache = new WeakMap<DataValidationRule, string>();
  const groupsBySourceRule = new Map<string, DataValidationRule[]>();
  for (const rule of rules) {
    const groups = groupsBySourceRule.get(rule.id) ?? [];
    let matchingGroup: DataValidationRule | undefined;
    for (const group of groups) {
      const groupAnchor = (
        group.condition.kind === "number"
        || group.condition.kind === "customFormula"
      )
        ? group.condition.formulaAnchor
        : undefined;
      const candidateAnchor = (
        rule.condition.kind === "number"
        || rule.condition.kind === "customFormula"
      )
        ? rule.condition.formulaAnchor
        : undefined;
      if (!groupAnchor || !candidateAnchor) {
        if (
          !groupAnchor
          && !candidateAnchor
          && getDataValidationRuleSemantics(rule, semanticsCache)
            === getDataValidationRuleSemantics(group, semanticsCache)
        ) {
          matchingGroup = group;
          break;
        }
        continue;
      }
      const candidateAtGroupAnchor = reanchorDataValidationRule(
        rule,
        groupAnchor,
        groupAnchor.row - candidateAnchor.row,
        groupAnchor.col - candidateAnchor.col,
      );
      const groupAtCandidateAnchor = reanchorDataValidationRule(
        group,
        candidateAnchor,
        candidateAnchor.row - groupAnchor.row,
        candidateAnchor.col - groupAnchor.col,
      );
      // Formula translation is intentionally checked in both directions.
      // Moving a valid relative reference toward the worksheet boundary may
      // collapse it to #REF!, which cannot be translated back losslessly.
      if (
        getDataValidationRuleSemantics(candidateAtGroupAnchor, semanticsCache)
          === getDataValidationRuleSemantics(group, semanticsCache)
        && getDataValidationRuleSemantics(groupAtCandidateAnchor, semanticsCache)
          === getDataValidationRuleSemantics(rule, semanticsCache)
      ) {
        matchingGroup = group;
        break;
      }
    }

    if (matchingGroup) {
      matchingGroup.ranges.push(...rule.ranges.map((range) => ({
        start: { ...range.start },
        end: { ...range.end },
      })));
    } else {
      groups.push(cloneDataValidationRule(rule));
      groupsBySourceRule.set(rule.id, groups);
    }
  }

  return Array.from(groupsBySourceRule.values()).flatMap((groups) => (
    groups.map((rule) => ({
      ...rule,
      ranges: coalesceSelectionRanges(rule.ranges),
    }))
  ));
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
    rules: coalesceDataValidationRules(copiedRules),
  };
}

export function replaceDataValidationRules(
  engine: SpreadsheetEngine,
  sheetId: string,
  plan: DataValidationCopyPlan,
): void {
  engine.replaceDataValidationRules(sheetId, plan.targetRanges, plan.rules);
}
