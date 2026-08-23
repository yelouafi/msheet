import {
  createBorderEdgeKey,
  getBorderContributionForOwner,
  getBorderEdgeOwnerForSide,
  getCellBorderEdgeRef,
  withBorderEdgeContribution,
  type BorderSide,
} from "@msheet/core/borders";
import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import { coalesceSelectionRanges } from "@msheet/core/selection";
import type {
  BorderContribution,
  ConditionalFormatColorScaleStop,
  ConditionalFormatCondition,
  ConditionalFormatDataBarStop,
  ConditionalFormatFormulaOperand,
  ConditionalFormatIconSetThreshold,
  ConditionalFormatNumberOperand,
  ConditionalFormatRule,
  ConditionalFormatTextOperand,
  DataValidationOperand,
  DataValidationRule,
  SelectionRange,
  Worksheet,
} from "@msheet/core/types";
import { cloneConditionalFormatRule } from "@msheet/conditional-formatting";
import { translateFormulaReferences } from "@msheet/formula-language";
import { cloneDataValidationRule } from "./data-validation";

const BORDER_SIDES = ["top", "right", "bottom", "left"] as const satisfies readonly BorderSide[];

function boundsToRange(bounds: RectBounds): SelectionRange {
  return {
    start: { ...bounds.topLeft },
    end: { ...bounds.bottomRight },
  };
}

function intersectBounds(left: RectBounds, right: RectBounds): RectBounds | null {
  const top = Math.max(left.topLeft.row, right.topLeft.row);
  const bottom = Math.min(left.bottomRight.row, right.bottomRight.row);
  const startCol = Math.max(left.topLeft.col, right.topLeft.col);
  const endCol = Math.min(left.bottomRight.col, right.bottomRight.col);
  return top <= bottom && startCol <= endCol
    ? {
        topLeft: { row: top, col: startCol },
        bottomRight: { row: bottom, col: endCol },
      }
    : null;
}

function subtractBounds(source: RectBounds, clipped: RectBounds): RectBounds[] {
  const remaining: RectBounds[] = [];
  if (source.topLeft.row < clipped.topLeft.row) {
    remaining.push({
      topLeft: { ...source.topLeft },
      bottomRight: {
        row: clipped.topLeft.row - 1,
        col: source.bottomRight.col,
      },
    });
  }
  if (clipped.bottomRight.row < source.bottomRight.row) {
    remaining.push({
      topLeft: {
        row: clipped.bottomRight.row + 1,
        col: source.topLeft.col,
      },
      bottomRight: { ...source.bottomRight },
    });
  }
  if (source.topLeft.col < clipped.topLeft.col) {
    remaining.push({
      topLeft: {
        row: clipped.topLeft.row,
        col: source.topLeft.col,
      },
      bottomRight: {
        row: clipped.bottomRight.row,
        col: clipped.topLeft.col - 1,
      },
    });
  }
  if (clipped.bottomRight.col < source.bottomRight.col) {
    remaining.push({
      topLeft: {
        row: clipped.topLeft.row,
        col: clipped.bottomRight.col + 1,
      },
      bottomRight: {
        row: clipped.bottomRight.row,
        col: source.bottomRight.col,
      },
    });
  }
  return remaining;
}

function createSourceToDestinationRows(
  sourceRows: readonly number[],
  orderedRows: readonly number[],
): Map<number, number> | null {
  if (sourceRows.length !== orderedRows.length) return null;
  const sourceSet = new Set(sourceRows);
  if (
    sourceSet.size !== sourceRows.length
    || orderedRows.some((row) => !sourceSet.has(row))
    || new Set(orderedRows).size !== orderedRows.length
  ) {
    return null;
  }
  return new Map(orderedRows.map((sourceRow, index) => [sourceRow, sourceRows[index]!]));
}

function addRangeGroup(
  groups: Map<number, SelectionRange[]>,
  offset: number,
  range: SelectionRange,
): void {
  const ranges = groups.get(offset) ?? [];
  ranges.push(range);
  groups.set(offset, ranges);
}

function permuteRuleRangeGroups(
  ranges: readonly SelectionRange[],
  permutationBounds: RectBounds,
  sourceToDestination: ReadonlyMap<number, number>,
): Map<number, SelectionRange[]> {
  const groups = new Map<number, SelectionRange[]>();
  for (const range of ranges) {
    const rangeBounds = normalizeBounds(range);
    const intersection = intersectBounds(rangeBounds, permutationBounds);
    if (!intersection) {
      addRangeGroup(groups, 0, boundsToRange(rangeBounds));
      continue;
    }

    for (const remaining of subtractBounds(rangeBounds, intersection)) {
      addRangeGroup(groups, 0, boundsToRange(remaining));
    }
    for (let row = intersection.topLeft.row; row <= intersection.bottomRight.row; row += 1) {
      const destinationRow = sourceToDestination.get(row);
      if (destinationRow === undefined) continue;
      addRangeGroup(groups, destinationRow - row, {
        start: { row: destinationRow, col: intersection.topLeft.col },
        end: { row: destinationRow, col: intersection.bottomRight.col },
      });
    }
  }
  return new Map([...groups].map(([offset, groupRanges]) => [
    offset,
    coalesceSelectionRanges(groupRanges),
  ]));
}

function combineRangeGroups(groups: ReadonlyMap<number, readonly SelectionRange[]>): SelectionRange[] {
  return coalesceSelectionRanges([...groups.values()].flat());
}

function orderedRangeGroups(groups: ReadonlyMap<number, SelectionRange[]>): Array<[number, SelectionRange[]]> {
  return [...groups].sort(([left], [right]) => {
    if (left === 0) return -1;
    if (right === 0) return 1;
    return left - right;
  });
}

function translateValidationOperand(
  operand: DataValidationOperand,
  rowOffset: number,
  colOffset: number,
): DataValidationOperand {
  return operand.kind === "formula"
    ? {
        kind: "formula",
        formula: translateFormulaReferences(operand.formula, rowOffset, colOffset),
      }
    : { ...operand };
}

function dataValidationRuleHasFormula(rule: DataValidationRule): boolean {
  return rule.condition.kind === "customFormula"
    || (
      rule.condition.kind === "number"
      && (
        rule.condition.operand.kind === "formula"
        || rule.condition.operand2?.kind === "formula"
      )
    );
}

function permuteDataValidationRuleGroup(
  rule: DataValidationRule,
  ranges: SelectionRange[],
  rowOffset: number,
  id: string,
): DataValidationRule {
  const cloned = cloneDataValidationRule(rule);
  if (cloned.condition.kind !== "number" && cloned.condition.kind !== "customFormula") {
    return { ...cloned, id, ranges };
  }

  const originalAnchor = cloned.condition.formulaAnchor
    ?? normalizeBounds(cloned.ranges[0]!).topLeft;
  const nextAnchor = {
    row: originalAnchor.row + rowOffset,
    col: originalAnchor.col,
  };
  if (cloned.condition.kind === "customFormula") {
    return {
      ...cloned,
      id,
      ranges,
      condition: {
        ...cloned.condition,
        formula: translateFormulaReferences(cloned.condition.formula, rowOffset, 0),
        formulaAnchor: { ...nextAnchor },
      },
    };
  }

  return {
    ...cloned,
    id,
    ranges,
    condition: {
      ...cloned.condition,
      operand: translateValidationOperand(cloned.condition.operand, rowOffset, 0),
      ...(cloned.condition.operand2
        ? { operand2: translateValidationOperand(cloned.condition.operand2, rowOffset, 0) }
        : {}),
      formulaAnchor: { ...nextAnchor },
    },
  };
}

function permuteDataValidationRule(
  rule: DataValidationRule,
  permutationBounds: RectBounds,
  sourceToDestination: ReadonlyMap<number, number>,
  nextRuleId: () => string,
): DataValidationRule[] {
  const groups = permuteRuleRangeGroups(rule.ranges, permutationBounds, sourceToDestination);
  if (groups.size === 0) return [];
  if (!dataValidationRuleHasFormula(rule)) {
    return [{
      ...cloneDataValidationRule(rule),
      ranges: combineRangeGroups(groups),
    }];
  }
  return orderedRangeGroups(groups).map(([offset, ranges], index) => (
    permuteDataValidationRuleGroup(rule, ranges, offset, index === 0 ? rule.id : nextRuleId())
  ));
}

function translateFormulaOperand(
  operand: ConditionalFormatFormulaOperand,
  rowOffset: number,
  colOffset: number,
): ConditionalFormatFormulaOperand {
  return {
    kind: "formula",
    formula: translateFormulaReferences(operand.formula, rowOffset, colOffset),
  };
}

function translateNumberOperand(
  operand: ConditionalFormatNumberOperand,
  rowOffset: number,
  colOffset: number,
): ConditionalFormatNumberOperand {
  return typeof operand === "number"
    ? operand
    : translateFormulaOperand(operand, rowOffset, colOffset);
}

function translateTextOperand(
  operand: ConditionalFormatTextOperand,
  rowOffset: number,
  colOffset: number,
): ConditionalFormatTextOperand {
  return typeof operand === "string"
    ? operand
    : translateFormulaOperand(operand, rowOffset, colOffset);
}

function translateStop<T extends ConditionalFormatColorScaleStop | ConditionalFormatDataBarStop | ConditionalFormatIconSetThreshold>(
  stop: T | undefined,
  rowOffset: number,
  colOffset: number,
): T | undefined {
  if (!stop || !("value" in stop) || typeof stop.value === "number") return stop;
  return {
    ...stop,
    value: translateFormulaOperand(stop.value, rowOffset, colOffset),
  } as T;
}

function translateConditionalFormatCondition(
  condition: ConditionalFormatCondition,
  rowOffset: number,
  colOffset: number,
): ConditionalFormatCondition {
  switch (condition.type) {
    case "cellValue":
      return condition.operator === "between" || condition.operator === "notBetween"
        ? {
            type: "cellValue",
            operator: condition.operator,
            value: translateNumberOperand(condition.value, rowOffset, colOffset),
            value2: translateNumberOperand(condition.value2, rowOffset, colOffset),
          }
        : {
            type: "cellValue",
            operator: condition.operator,
            value: translateNumberOperand(condition.value, rowOffset, colOffset),
          };
    case "text":
      return {
        type: "text",
        operator: condition.operator,
        value: translateTextOperand(condition.value, rowOffset, colOffset),
      };
    case "colorScale":
      return {
        ...condition,
        min: translateStop(condition.min, rowOffset, colOffset),
        mid: translateStop(condition.mid, rowOffset, colOffset),
        max: translateStop(condition.max, rowOffset, colOffset),
      };
    case "dataBar":
      return {
        ...condition,
        min: translateStop(condition.min, rowOffset, colOffset),
        max: translateStop(condition.max, rowOffset, colOffset),
      };
    case "iconSet":
      return {
        ...condition,
        thresholds: [
          translateStop(condition.thresholds[0], rowOffset, colOffset)!,
          translateStop(condition.thresholds[1], rowOffset, colOffset)!,
        ],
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
            value: translateNumberOperand(condition.value, rowOffset, colOffset),
          };
      }
    case "blank":
    case "error":
    case "duplicateValues":
    case "rankedValues":
    case "averageValues":
      return condition;
  }
}

function conditionalFormatConditionHasFormula(condition: ConditionalFormatCondition): boolean {
  switch (condition.type) {
    case "formula":
      return true;
    case "cellValue":
      return typeof condition.value !== "number"
        || ((condition.operator === "between" || condition.operator === "notBetween")
          && typeof condition.value2 !== "number");
    case "text":
      return typeof condition.value !== "string";
    case "colorScale":
      return [condition.min, condition.mid, condition.max].some((stop) => (
        stop && "value" in stop && typeof stop.value !== "number"
      ));
    case "dataBar":
      return [condition.min, condition.max].some((stop) => (
        stop && "value" in stop && typeof stop.value !== "number"
      ));
    case "iconSet":
      return condition.thresholds.some((threshold) => typeof threshold.value !== "number");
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
          return false;
        default:
          return typeof condition.value !== "number";
      }
    case "blank":
    case "error":
    case "duplicateValues":
    case "rankedValues":
    case "averageValues":
      return false;
  }
}

function permuteConditionalFormatRuleGroup(
  rule: ConditionalFormatRule,
  ranges: SelectionRange[],
  id: string,
): ConditionalFormatRule {
  const cloned = cloneConditionalFormatRule(rule);
  const originalAnchor = normalizeBounds(cloned.ranges[0]!).topLeft;
  const nextAnchor = normalizeBounds(ranges[0]!).topLeft;
  return {
    ...cloned,
    id,
    ranges,
    condition: translateConditionalFormatCondition(
      cloned.condition,
      nextAnchor.row - originalAnchor.row,
      nextAnchor.col - originalAnchor.col,
    ),
  };
}

function permuteConditionalFormatRule(
  rule: ConditionalFormatRule,
  permutationBounds: RectBounds,
  sourceToDestination: ReadonlyMap<number, number>,
  nextRuleId: () => string,
): ConditionalFormatRule[] {
  const groups = permuteRuleRangeGroups(rule.ranges, permutationBounds, sourceToDestination);
  if (groups.size === 0) return [];
  if (!conditionalFormatConditionHasFormula(rule.condition)) {
    return [permuteConditionalFormatRuleGroup(rule, combineRangeGroups(groups), rule.id)];
  }
  return orderedRangeGroups(groups).map(([, ranges], index) => (
    permuteConditionalFormatRuleGroup(rule, ranges, index === 0 ? rule.id : nextRuleId())
  ));
}

function readBorderContribution(
  sheet: Worksheet,
  row: number,
  col: number,
  side: BorderSide,
): BorderContribution | undefined {
  const ref = getCellBorderEdgeRef(row, col, side);
  const contribution = getBorderContributionForOwner(
    sheet.borderEdges[createBorderEdgeKey(ref.axis, ref.line, ref.offset)],
    getBorderEdgeOwnerForSide(side),
  );
  return contribution
    ? { style: { ...contribution.style }, order: contribution.order }
    : undefined;
}

function writeBorderContribution(
  sheet: Worksheet,
  row: number,
  col: number,
  side: BorderSide,
  contribution: BorderContribution | undefined,
): void {
  const ref = getCellBorderEdgeRef(row, col, side);
  const key = createBorderEdgeKey(ref.axis, ref.line, ref.offset);
  const next = withBorderEdgeContribution(
    sheet.borderEdges[key],
    getBorderEdgeOwnerForSide(side),
    contribution?.style ?? null,
    contribution?.order ?? 0,
  );
  if (next) sheet.borderEdges[key] = next;
  else delete sheet.borderEdges[key];
}

function permuteCellOwnedBorders(
  sheet: Worksheet,
  bounds: RectBounds,
  sourceRows: readonly number[],
  orderedRows: readonly number[],
): void {
  const snapshots = new Map<string, BorderContribution | undefined>();
  for (const sourceRow of sourceRows) {
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
      for (const side of BORDER_SIDES) {
        snapshots.set(`${sourceRow},${col},${side}`, readBorderContribution(
          sheet,
          sourceRow,
          col,
          side,
        ));
      }
    }
  }

  for (const destinationRow of sourceRows) {
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
      for (const side of BORDER_SIDES) {
        writeBorderContribution(sheet, destinationRow, col, side, undefined);
      }
    }
  }

  for (let index = 0; index < orderedRows.length; index += 1) {
    const sourceRow = orderedRows[index]!;
    const destinationRow = sourceRows[index]!;
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
      for (const side of BORDER_SIDES) {
        writeBorderContribution(
          sheet,
          destinationRow,
          col,
          side,
          snapshots.get(`${sourceRow},${col},${side}`),
        );
      }
    }
  }
}

export interface WorksheetRowBundleMetadataIdCounts {
  conditionalFormats: number;
  dataValidationRules: number;
}

export interface WorksheetRowBundleMetadataIdPlan {
  conditionalFormatIds: readonly string[];
  dataValidationRuleIds: readonly string[];
}

/** Counts split-rule identities without touching worksheet state or counters. */
export function countWorksheetRowBundleMetadataIds(
  sheet: Worksheet,
  bounds: RectBounds,
  sourceRows: readonly number[],
  orderedRows: readonly number[],
): WorksheetRowBundleMetadataIdCounts {
  const sourceToDestination = createSourceToDestinationRows(sourceRows, orderedRows);
  if (!sourceToDestination || sourceRows.length === 0) {
    return { conditionalFormats: 0, dataValidationRules: 0 };
  }
  const permutationBounds: RectBounds = {
    topLeft: { row: sourceRows[0]!, col: bounds.topLeft.col },
    bottomRight: {
      row: sourceRows[sourceRows.length - 1]!,
      col: bounds.bottomRight.col,
    },
  };
  const countSplitIds = <Rule>(
    rules: readonly Rule[],
    ranges: (rule: Rule) => readonly SelectionRange[],
    hasFormula: (rule: Rule) => boolean,
  ): number => rules.reduce((count, rule) => {
    if (!hasFormula(rule)) return count;
    const groupCount = permuteRuleRangeGroups(
      ranges(rule),
      permutationBounds,
      sourceToDestination,
    ).size;
    return count + Math.max(0, groupCount - 1);
  }, 0);
  return {
    dataValidationRules: countSplitIds(
      sheet.dataValidationRules ?? [],
      (rule) => rule.ranges,
      dataValidationRuleHasFormula,
    ),
    conditionalFormats: countSplitIds(
      sheet.conditionalFormats ?? [],
      (rule) => rule.ranges,
      (rule) => conditionalFormatConditionHasFormula(rule.condition),
    ),
  };
}

/** Permutes worksheet metadata owned by the cells in a row-sort rectangle. */
export function permuteWorksheetRowBundleMetadata(
  sheet: Worksheet,
  bounds: RectBounds,
  sourceRows: readonly number[],
  orderedRows: readonly number[],
  idPlan: WorksheetRowBundleMetadataIdPlan,
): void {
  const sourceToDestination = createSourceToDestinationRows(sourceRows, orderedRows);
  if (!sourceToDestination || sourceRows.length === 0) return;
  const permutationBounds: RectBounds = {
    topLeft: { row: sourceRows[0]!, col: bounds.topLeft.col },
    bottomRight: {
      row: sourceRows[sourceRows.length - 1]!,
      col: bounds.bottomRight.col,
    },
  };

  let dataValidationIdIndex = 0;
  let conditionalFormatIdIndex = 0;
  const nextPlannedId = (
    ids: readonly string[],
    index: number,
    label: string,
  ): string => {
    const id = ids[index];
    if (!id) throw new RangeError(`${label} id plan is incomplete.`);
    return id;
  };

  permuteCellOwnedBorders(sheet, bounds, sourceRows, orderedRows);
  const dataValidationRules = (sheet.dataValidationRules ?? []).flatMap((rule) => (
    permuteDataValidationRule(
      rule,
      permutationBounds,
      sourceToDestination,
      () => nextPlannedId(
        idPlan.dataValidationRuleIds,
        dataValidationIdIndex++,
        "Data-validation",
      ),
    )
  ));
  sheet.dataValidationRules = dataValidationRules.length > 0
    ? dataValidationRules
    : undefined;
  const conditionalFormats = (sheet.conditionalFormats ?? []).flatMap((rule) => (
    permuteConditionalFormatRule(
      rule,
      permutationBounds,
      sourceToDestination,
      () => nextPlannedId(
        idPlan.conditionalFormatIds,
        conditionalFormatIdIndex++,
        "Conditional-format",
      ),
    )
  ));
  sheet.conditionalFormats = conditionalFormats.length > 0
    ? conditionalFormats.map((rule, priority) => ({ ...rule, priority }))
    : undefined;
  if (
    dataValidationIdIndex !== idPlan.dataValidationRuleIds.length
    || conditionalFormatIdIndex !== idPlan.conditionalFormatIds.length
  ) {
    throw new RangeError("Worksheet row-permutation id plan is inconsistent.");
  }
}
