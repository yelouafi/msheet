import type {
  CellCoord,
  DataValidationRule,
  SelectionRange,
  SelectionState,
  Worksheet,
} from "@msheet/core/types";
import {
  cloneDataValidationRule,
  type SpreadsheetEngine,
} from "@msheet/workbook";
import type { SpreadsheetClipboard } from "./clipboard";
import { offsetRange } from "./conditional-format-ranges";
import {
  addDataValidationRule,
  buildDataValidationCopyPlan,
  captureDataValidationRules,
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
  return captureDataValidationRules(sheet, selection);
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
  if (clipboardMode === "copy") {
    const plan = buildDataValidationCopyPlan(
      clipboard.dataValidationRules ?? [],
      clipboard.bounds,
      targetAnchor,
    );
    return { sourceRanges, targetRanges, rules: plan.rules };
  }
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
