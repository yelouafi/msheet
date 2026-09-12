import type { DeepReadonly } from "@msheet/core/readonly";
import type {
  CellCoord,
  DataValidationRule,
  SelectionRange,
  SelectionState,
  Worksheet,
} from "@msheet/core/types";
import type { MoveFormulaReferenceOptions } from "@msheet/formula-language";
import {cloneDataValidationRule} from "@msheet/data-validation";
import {type SpreadsheetEngine} from "@msheet/workbook";
import type { SpreadsheetClipboard } from "./clipboard";
import { offsetRange } from "./conditional-format-ranges";
import {
  transformClipboardRelativeRanges,
  type ClipboardRangeTransformOptions,
} from "./conditional-format-clipboard";
import {
  buildDataValidationCopyPlan,
  captureDataValidationRules,
  coalesceDataValidationRules,
  reanchorDataValidationRule,
} from "./data-validation-copy";

export interface DataValidationPastePlan {
  sourceRanges: SelectionRange[];
  targetRanges: SelectionRange[];
  rules: DataValidationRule[];
}

function getAbsoluteClipboardRanges(
  clipboard: SpreadsheetClipboard,
  anchor: CellCoord,
  options: ClipboardRangeTransformOptions = {},
): SelectionRange[] {
  if (options.skipBlanks || options.transpose) {
    const ranges = clipboard.ranges?.length
      ? clipboard.ranges
      : [{
          start: { row: 0, col: 0 },
          end: {
            row: clipboard.bounds.bottomRight.row - clipboard.bounds.topLeft.row,
            col: clipboard.bounds.bottomRight.col - clipboard.bounds.topLeft.col,
          },
        }];
    return transformClipboardRelativeRanges(clipboard, ranges, anchor, options);
  }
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
  sheet: DeepReadonly<Worksheet>,
  selection: SelectionState,
): DataValidationRule[] {
  // Capture is pure and returns owned clones.
  return captureDataValidationRules(sheet as Worksheet, selection);
}

export function buildDataValidationPastePlan(
  clipboard: SpreadsheetClipboard,
  clipboardMode: "copy" | "cut",
  targetAnchor: CellCoord,
  cutMoveSheets?: { source: string; target: string },
  options: ClipboardRangeTransformOptions = {},
  precedingFormulaReferenceMoves: readonly MoveFormulaReferenceOptions[] = [],
): DataValidationPastePlan {
  const sourceRanges = clipboardMode === "cut"
    ? getAbsoluteClipboardRanges(clipboard, clipboard.bounds.topLeft)
    : [];
  const targetRanges = getAbsoluteClipboardRanges(clipboard, targetAnchor, options);
  const clipboardRules = (clipboard.dataValidationRules ?? []).map((rule) => (
    precedingFormulaReferenceMoves.reduce((candidate, move) => {
      const formulaAnchor = (
        candidate.condition.kind === "number"
        || candidate.condition.kind === "customFormula"
      )
        ? candidate.condition.formulaAnchor
        : undefined;
      return formulaAnchor
        ? reanchorDataValidationRule(candidate, formulaAnchor, 0, 0, move)
        : candidate;
    }, rule)
  ));
  if (clipboardMode === "copy") {
    if (options.skipBlanks || options.transpose) {
      const rules = clipboardRules.flatMap((rule) => {
        const ranges = transformClipboardRelativeRanges(
          clipboard,
          rule.ranges,
          targetAnchor,
          options,
        );
        if (ranges.length === 0) return [];
        const relativeFormulaAnchor = (
          rule.condition.kind === "number"
          || rule.condition.kind === "customFormula"
        )
          ? rule.condition.formulaAnchor
          : undefined;
        const cloned = relativeFormulaAnchor
          ? (() => {
              const nextAnchor = {
                row: targetAnchor.row + (options.transpose
                  ? relativeFormulaAnchor.col
                  : relativeFormulaAnchor.row),
                col: targetAnchor.col + (options.transpose
                  ? relativeFormulaAnchor.row
                  : relativeFormulaAnchor.col),
              };
              const capturedAnchor = {
                row: clipboard.bounds.topLeft.row + relativeFormulaAnchor.row,
                col: clipboard.bounds.topLeft.col + relativeFormulaAnchor.col,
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
      return { sourceRanges, targetRanges, rules };
    }
    const plan = buildDataValidationCopyPlan(
      clipboardRules,
      clipboard.bounds,
      targetAnchor,
    );
    return { sourceRanges, targetRanges, rules: plan.rules };
  }
  const rules = clipboardRules.map((rule) => {
    const cloned = (
      rule.condition.kind === "number"
      || rule.condition.kind === "customFormula"
    ) && rule.condition.formulaAnchor
      ? reanchorDataValidationRule(
          rule,
          {
            row: targetAnchor.row + rule.condition.formulaAnchor.row,
            col: targetAnchor.col + rule.condition.formulaAnchor.col,
          },
          0,
          0,
          clipboardMode === "cut" && cutMoveSheets
            ? {
                sourceSheetName: cutMoveSheets.source,
                targetSheetName: cutMoveSheets.target,
                referenceHostSheetName: cutMoveSheets.source,
                outputHostSheetName: cutMoveSheets.target,
                sourceStart: clipboard.bounds.topLeft,
                sourceEnd: clipboard.bounds.bottomRight,
                targetStart: targetAnchor,
              }
            : undefined,
        )
      : cloneDataValidationRule(rule);
    return {
      ...cloned,
      ranges: rule.ranges.map((range) => offsetRange(range, targetAnchor.row, targetAnchor.col)),
    };
  });

  return { sourceRanges, targetRanges, rules };
}

export function pasteDataValidationRules(
  engine: SpreadsheetEngine,
  clipboard: SpreadsheetClipboard,
  clipboardMode: "copy" | "cut",
  targetSheetId: string,
  targetAnchors: CellCoord[],
  options: ClipboardRangeTransformOptions = {},
  precedingFormulaReferenceMoves: readonly MoveFormulaReferenceOptions[] = [],
): SelectionRange[] {
  const plans = targetAnchors.map((targetAnchor) => (
    buildDataValidationPastePlan(
      clipboard,
      clipboardMode,
      targetAnchor,
      clipboardMode === "cut"
        ? (() => {
            const source = engine.getSheet(clipboard.sourceSheetId)?.name;
            const target = engine.getSheet(targetSheetId)?.name;
            return source && target ? { source, target } : undefined;
          })()
        : undefined,
      options,
      precedingFormulaReferenceMoves,
    )
  ));
  const sourceRanges = clipboardMode === "cut"
    ? plans[0]?.sourceRanges ?? []
    : [];
  const targetRanges = plans.flatMap((plan) => plan.targetRanges);
  const rules = plans.flatMap((plan) => plan.rules);

  engine.replaceDataValidationRangeBundle({
    ...(sourceRanges.length > 0
      ? {
          source: {
            sheetId: clipboard.sourceSheetId,
            ranges: sourceRanges,
          },
        }
      : {}),
    target: {
      sheetId: targetSheetId,
      ranges: targetRanges,
      rules: coalesceDataValidationRules(rules),
    },
  });
  return targetRanges;
}
