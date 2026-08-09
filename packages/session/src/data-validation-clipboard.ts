import { normalizeBounds } from "@msheet/core/bounds";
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

function reanchorDataValidationRule(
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
      let capturedAnchor: CellCoord | null = null;
      for (const ruleRange of rule.ranges) {
        const ruleBounds = normalizeBounds(ruleRange);
        for (const selectedBounds of selectionBounds) {
          const intersection = intersectRectBounds(ruleBounds, selectedBounds);
          if (!intersection) continue;
          capturedAnchor ??= { ...intersection.topLeft };
          ranges.push(boundsToSelectionRange(
            intersection,
            -clipboardBounds.topLeft.row,
            -clipboardBounds.topLeft.col,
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
              row: capturedAnchor!.row - clipboardBounds.topLeft.row,
              col: capturedAnchor!.col - clipboardBounds.topLeft.col,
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

export function buildDataValidationPastePlan(
  clipboard: SpreadsheetClipboard,
  clipboardMode: "copy" | "cut",
  targetAnchor: CellCoord,
  cutMoveSheets?: { source: string; target: string },
): DataValidationPastePlan {
  const sourceRanges = clipboardMode === "cut"
    ? getAbsoluteClipboardRanges(clipboard, clipboard.bounds.topLeft)
    : [];
  const targetRanges = getAbsoluteClipboardRanges(clipboard, targetAnchor);
  const rules = (clipboard.dataValidationRules ?? []).map((rule) => {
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
          clipboardMode === "copy"
            ? targetAnchor.row - clipboard.bounds.topLeft.row
            : 0,
          clipboardMode === "copy"
            ? targetAnchor.col - clipboard.bounds.topLeft.col
            : 0,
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

export function pasteDataValidationRules(
  engine: SpreadsheetEngine,
  clipboard: SpreadsheetClipboard,
  clipboardMode: "copy" | "cut",
  targetSheetId: string,
  targetAnchors: CellCoord[],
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
    )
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
  return targetRanges;
}
