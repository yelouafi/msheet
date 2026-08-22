import { normalizeBounds } from "@msheet/core/bounds";
import {
  createBorderEdgeKey,
  getBorderContributionForOwner,
  getBorderEdgeOwnerForSide,
  getCellBorderEdgeRef,
  type BorderSide,
} from "@msheet/core/borders";
import { cellKey } from "@msheet/core/cell-address";
import type { NumericBackend } from "@msheet/core/numeric";
import {
  buildDateSerial,
  getSerialDateParts,
  parseTemporalInput,
  type DateOrderPreference,
} from "@msheet/core/temporal";
import type {
  BorderStyle,
  CellCoord,
  CellData,
  ConditionalFormatRule,
  DataValidationOperand,
  DataValidationRule,
  SelectionRange,
  Worksheet,
} from "@msheet/core/types";
import { translateFormulaReferences } from "@msheet/formula-language";
import type { BorderEdgePatch, CellWrite } from "./workbook-kernel-shared";
import { cloneDataValidationRule } from "./data-validation";
import { cloneConditionalFormatRule } from "@msheet/conditional-formatting";
import { rewriteConditionalFormatConditionFormulas } from "./conditional-format-formulas";
import {
  captureWorkbookCellTransferPayload,
  cloneWorkbookCell,
  createWorkbookCellTransferWrite,
} from "./cell-transfer";

export type WorkbookFillDirection = "down" | "up" | "left" | "right";

export type WorkbookFillSeriesType =
  | "number"
  | "date"
  | "weekday"
  | "month"
  | "text-number";

export type WorkbookFillOptions =
  | {
      kind: "copy";
      direction: WorkbookFillDirection;
    }
  | {
      kind: "series";
      direction: WorkbookFillDirection;
      seriesType: WorkbookFillSeriesType;
      step: number;
      stopValue?: number | string;
    };

export interface WorkbookFillPlanOptions {
  dateOrderPreference: DateOrderPreference;
  locale?: string;
  numericBackend: NumericBackend;
  options: WorkbookFillOptions;
  range: SelectionRange;
  sheet: Worksheet;
  sheetId: string;
}

export interface WorkbookFillPlan {
  borderPatches: BorderEdgePatch[];
  metadataPlan: WorkbookRangeFillMetadataPlan;
  targetCoords: CellCoord[];
  writes: CellWrite[];
}

function emptyRangeFillMetadataPlan(): WorkbookRangeFillMetadataPlan {
  return {
    borderPatches: [],
    conditionalFormats: [],
    dataValidationRules: [],
    targetCoords: [],
    targetRanges: [],
  };
}

export interface WorkbookRangeFillCellMapping {
  source: CellCoord;
  target: CellCoord;
}

/**
 * Range-owned metadata transferred alongside fill cell writes. Both ordinary
 * fill and Session autofill consume this plan so every transferable Worksheet
 * range store follows the same source-to-target mapping.
 */
export interface WorkbookRangeFillMetadataPlan {
  borderPatches: BorderEdgePatch[];
  conditionalFormats: ConditionalFormatRule[];
  dataValidationRules: DataValidationRule[];
  targetCoords: CellCoord[];
  targetRanges: SelectionRange[];
}

const BORDER_SIDES = ["top", "right", "bottom", "left"] as const satisfies readonly BorderSide[];

function isFormulaInput(input: string): boolean {
  return input.trimStart().startsWith("=");
}

function sourceCoordForTarget(
  target: CellCoord,
  bounds: ReturnType<typeof normalizeBounds>,
  direction: WorkbookFillDirection,
): CellCoord {
  switch (direction) {
    case "down":
      return { row: bounds.topLeft.row, col: target.col };
    case "up":
      return { row: bounds.bottomRight.row, col: target.col };
    case "right":
      return { row: target.row, col: bounds.topLeft.col };
    case "left":
      return { row: target.row, col: bounds.bottomRight.col };
  }
}

function distanceFromSourceEdge(
  target: CellCoord,
  bounds: ReturnType<typeof normalizeBounds>,
  direction: WorkbookFillDirection,
): number {
  switch (direction) {
    case "down":
      return target.row - bounds.topLeft.row;
    case "up":
      return bounds.bottomRight.row - target.row;
    case "right":
      return target.col - bounds.topLeft.col;
    case "left":
      return bounds.bottomRight.col - target.col;
  }
}

function isSourceEdge(
  coord: CellCoord,
  bounds: ReturnType<typeof normalizeBounds>,
  direction: WorkbookFillDirection,
): boolean {
  return distanceFromSourceEdge(coord, bounds, direction) === 0;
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

function reanchorValidationRule(
  rule: DataValidationRule,
  nextAnchor: CellCoord,
): DataValidationRule {
  if (rule.condition.kind !== "number" && rule.condition.kind !== "customFormula") {
    return cloneDataValidationRule(rule);
  }
  const currentAnchor = rule.condition.formulaAnchor
    ?? normalizeBounds(rule.ranges[0]!).topLeft;
  const rowOffset = nextAnchor.row - currentAnchor.row;
  const colOffset = nextAnchor.col - currentAnchor.col;
  if (rule.condition.kind === "customFormula") {
    return {
      ...cloneDataValidationRule(rule),
      condition: {
        ...rule.condition,
        formula: translateFormulaReferences(rule.condition.formula, rowOffset, colOffset),
        formulaAnchor: { ...nextAnchor },
      },
    };
  }
  return {
    ...cloneDataValidationRule(rule),
    condition: {
      ...rule.condition,
      operand: translateValidationOperand(rule.condition.operand, rowOffset, colOffset),
      ...(rule.condition.operand2
        ? { operand2: translateValidationOperand(rule.condition.operand2, rowOffset, colOffset) }
        : {}),
      formulaAnchor: { ...nextAnchor },
    },
  };
}

function createCopiedCellWrite(
  sheet: Worksheet,
  sheetId: string,
  sourceCoord: CellCoord,
  target: CellCoord,
): CellWrite | null {
  const source = sheet.cells[cellKey(sourceCoord.row, sourceCoord.col)];
  const existing = sheet.cells[cellKey(target.row, target.col)];
  if (!source) {
    return existing
      ? { kind: "delete", sheetId, row: target.row, col: target.col }
      : null;
  }

  const rowOffset = target.row - sourceCoord.row;
  const colOffset = target.col - sourceCoord.col;
  const input = isFormulaInput(source.input)
    ? translateFormulaReferences(source.input, rowOffset, colOffset)
    : source.input;
  const payload = captureWorkbookCellTransferPayload(source);
  const translatedPayload = { ...payload, input };
  if (existing && JSON.stringify(captureWorkbookCellTransferPayload(existing))
    === JSON.stringify(translatedPayload)) {
    return null;
  }

  return createWorkbookCellTransferWrite({
    sheetId,
    row: target.row,
    col: target.col,
  }, payload, {
    input,
    ...(isFormulaInput(source.input) ? { formulaMode: "canonical" as const } : {}),
  });
}

function numericCellValue(cell: CellData | undefined, numericBackend: NumericBackend): number | null {
  if (!cell || typeof cell.value !== "object" || cell.value === null) return null;
  if (!("kind" in cell.value) || cell.value.kind !== numericBackend.id) return null;
  return numericBackend.toApproxNumber(cell.value);
}

function getValidSerialDateParts(serial: number): {
  year: number;
  month: number;
  day: number;
} | null {
  if (!Number.isSafeInteger(serial)) return null;
  const { year, month, day } = getSerialDateParts(serial);
  if (
    !Number.isInteger(year)
    || !Number.isInteger(month)
    || !Number.isInteger(day)
    || year < 100
    || year > 9_999
    || month < 1
    || month > 12
    || day < 1
    || day > 31
  ) {
    return null;
  }
  return { year, month, day };
}

function formatIsoDate(serial: number): string | null {
  const parts = getValidSerialDateParts(serial);
  if (!parts) return null;
  const { year, month, day } = parts;
  return `${String(year).padStart(4, "0")}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
}

function getSerialWeekday(serial: number): number | null {
  const parts = getValidSerialDateParts(serial);
  if (!parts) return null;
  return new Date(Date.UTC(parts.year, parts.month - 1, parts.day)).getUTCDay();
}

function addWeekdays(serial: number, count: number): number | null {
  if (!Number.isSafeInteger(count) || getValidSerialDateParts(serial) === null) return null;
  if (count === 0) return serial;
  const sign = Math.sign(count);
  let remaining = Math.abs(count);
  let result = serial;

  // Move a weekend source onto the first counted business day. This loop is
  // bounded to two iterations; all complete work weeks are then skipped in
  // one arithmetic operation.
  let weekday = getSerialWeekday(result);
  while (remaining > 0 && (weekday === 0 || weekday === 6)) {
    result += sign;
    weekday = getSerialWeekday(result);
    if (weekday === null) return null;
    if (weekday !== 0 && weekday !== 6) remaining -= 1;
  }

  const completeWeeks = Math.floor(remaining / 5);
  const weekOffset = completeWeeks * 7 * sign;
  if (!Number.isSafeInteger(weekOffset) || !Number.isSafeInteger(result + weekOffset)) {
    return null;
  }
  result += weekOffset;
  remaining %= 5;

  // At most four business days remain, plus a weekend crossing.
  while (remaining > 0) {
    result += sign;
    weekday = getSerialWeekday(result);
    if (weekday === null) return null;
    if (weekday !== 0 && weekday !== 6) remaining -= 1;
  }
  return getValidSerialDateParts(result) ? result : null;
}

function addMonths(serial: number, count: number): number | null {
  if (!Number.isSafeInteger(count)) return null;
  const parts = getValidSerialDateParts(serial);
  if (!parts) return null;
  const { year, month, day } = parts;
  const monthIndex = (year * 12) + (month - 1) + Math.trunc(count);
  if (!Number.isSafeInteger(monthIndex)) return null;
  const nextYear = Math.floor(monthIndex / 12);
  const nextMonthIndex = ((monthIndex % 12) + 12) % 12;
  if (nextYear < 100 || nextYear > 9_999) return null;
  const lastDay = new Date(Date.UTC(nextYear, nextMonthIndex + 1, 0)).getUTCDate();
  const result = buildDateSerial(nextYear, nextMonthIndex + 1, Math.min(day, lastDay));
  return getValidSerialDateParts(result) ? result : null;
}

function parseTextNumberPattern(input: string): {
  prefix: string;
  value: number;
  width: number;
  suffix: string;
} | null {
  const match = /^(.*?)(\d+)(\D*)$/.exec(input);
  if (!match) return null;
  return {
    prefix: match[1] ?? "",
    value: Number(match[2]),
    width: match[2]?.length ?? 1,
    suffix: match[3] ?? "",
  };
}

function exceedsStop(value: number, step: number, stopValue: number | null): boolean {
  if (stopValue === null) return false;
  return step > 0 ? value > stopValue : value < stopValue;
}

function resolveTemporalStopValue(
  stopValue: number | string | undefined,
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
): number | null {
  if (typeof stopValue === "number") return Number.isFinite(stopValue) ? stopValue : null;
  if (typeof stopValue !== "string" || stopValue.trim() === "") return null;
  return parseTemporalInput(stopValue, locale, dateOrderPreference)?.serialNumber ?? null;
}

function createSeriesInput(
  source: CellData | undefined,
  distance: number,
  options: Extract<WorkbookFillOptions, { kind: "series" }>,
  numericBackend: NumericBackend,
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
): string | null {
  const offset = options.step * distance;
  switch (options.seriesType) {
    case "number": {
      const start = numericCellValue(source, numericBackend);
      if (start === null) return null;
      const value = start + offset;
      if (!Number.isFinite(value)) return null;
      const stop = typeof options.stopValue === "number"
        ? options.stopValue
        : Number(options.stopValue ?? Number.NaN);
      if (exceedsStop(value, options.step, Number.isFinite(stop) ? stop : null)) return null;
      return numericBackend.toCanonicalString(numericBackend.fromNumber(value));
    }
    case "date":
    case "weekday":
    case "month": {
      if (source?.source?.kind !== "temporal" || source.source.temporalKind === "time") {
        return null;
      }
      const start = numericCellValue(source, numericBackend);
      if (start === null) return null;
      if (!Number.isSafeInteger(offset)) return null;
      const value = options.seriesType === "month"
        ? addMonths(start, offset)
        : options.seriesType === "weekday"
          ? addWeekdays(start, offset)
          : start + offset;
      if (value === null || getValidSerialDateParts(value) === null) return null;
      const stop = resolveTemporalStopValue(
        options.stopValue,
        locale,
        dateOrderPreference,
      );
      if (exceedsStop(value, options.step, stop)) return null;
      return formatIsoDate(value);
    }
    case "text-number": {
      const pattern = source ? parseTextNumberPattern(source.input) : null;
      if (!pattern) return null;
      const value = pattern.value + offset;
      if (!Number.isFinite(value)) return null;
      const stop = typeof options.stopValue === "number"
        ? options.stopValue
        : Number(options.stopValue ?? Number.NaN);
      if (exceedsStop(value, options.step, Number.isFinite(stop) ? stop : null)) return null;
      const absolute = Math.abs(Math.trunc(value)).toString().padStart(pattern.width, "0");
      return `${pattern.prefix}${value < 0 ? "-" : ""}${absolute}${pattern.suffix}`;
    }
  }
}

function borderStylesEqual(
  a: BorderStyle | undefined,
  b: BorderStyle | undefined,
): boolean {
  return a?.color === b?.color
    && a?.width === b?.width
    && a?.lineStyle === b?.lineStyle;
}

function createCopiedBorderPatches(
  sheet: Worksheet,
  source: CellCoord,
  target: CellCoord,
): BorderEdgePatch[] {
  const patches: BorderEdgePatch[] = [];
  for (const side of BORDER_SIDES) {
    const owner = getBorderEdgeOwnerForSide(side);
    const sourceRef = getCellBorderEdgeRef(source.row, source.col, side);
    const sourceStyle = getBorderContributionForOwner(
      sheet.borderEdges[createBorderEdgeKey(sourceRef.axis, sourceRef.line, sourceRef.offset)],
      owner,
    )?.style;
    const targetRef = getCellBorderEdgeRef(target.row, target.col, side);
    const targetKey = createBorderEdgeKey(targetRef.axis, targetRef.line, targetRef.offset);
    const targetStyle = getBorderContributionForOwner(sheet.borderEdges[targetKey], owner)?.style;
    if (borderStylesEqual(sourceStyle, targetStyle)) continue;
    patches.push({
      key: targetKey,
      owner,
      style: sourceStyle ? { ...sourceStyle } : null,
    });
  }
  return patches;
}

function coalesceCellCoords(coords: readonly CellCoord[]): SelectionRange[] {
  const rows = new Map<number, number[]>();
  for (const coord of coords) {
    const cols = rows.get(coord.row) ?? [];
    cols.push(coord.col);
    rows.set(coord.row, cols);
  }
  const horizontal: SelectionRange[] = [];
  for (const [row, columns] of [...rows].sort(([left], [right]) => left - right)) {
    const sorted = [...new Set(columns)].sort((left, right) => left - right);
    let start = sorted[0];
    let end = start;
    for (const col of sorted.slice(1)) {
      if (col === end! + 1) {
        end = col;
        continue;
      }
      horizontal.push({ start: { row, col: start! }, end: { row, col: end! } });
      start = col;
      end = col;
    }
    if (start !== undefined) {
      horizontal.push({ start: { row, col: start }, end: { row, col: end! } });
    }
  }

  const merged: SelectionRange[] = [];
  for (const range of horizontal) {
    const previous = merged.find((candidate) => (
      candidate.start.col === range.start.col
      && candidate.end.col === range.end.col
      && candidate.end.row + 1 === range.start.row
    ));
    if (previous) previous.end.row = range.end.row;
    else merged.push({ start: { ...range.start }, end: { ...range.end } });
  }
  return merged;
}

function coordInRange(coord: CellCoord, range: SelectionRange): boolean {
  const bounds = normalizeBounds(range);
  return coord.row >= bounds.topLeft.row
    && coord.row <= bounds.bottomRight.row
    && coord.col >= bounds.topLeft.col
    && coord.col <= bounds.bottomRight.col;
}

function dataValidationSemantics(rule: DataValidationRule): string {
  return JSON.stringify({
    condition: rule.condition,
    presentation: rule.presentation,
    invalidBehavior: rule.invalidBehavior,
    allowBlank: rule.allowBlank,
    inputMessage: rule.inputMessage,
    errorMessage: rule.errorMessage,
  });
}

function coalesceFillDataValidationRules(
  rules: readonly DataValidationRule[],
): DataValidationRule[] {
  const groups = new Map<string, DataValidationRule[]>();
  for (const rule of rules) {
    const sourceGroups = groups.get(rule.id) ?? [];
    let match: DataValidationRule | undefined;
    for (const group of sourceGroups) {
      const groupAnchor = normalizeBounds(group.ranges[0]!).topLeft;
      const candidateAnchor = normalizeBounds(rule.ranges[0]!).topLeft;
      const candidateAtGroup = reanchorValidationRule(rule, groupAnchor);
      const groupAtCandidate = reanchorValidationRule(group, candidateAnchor);
      if (
        dataValidationSemantics(candidateAtGroup) === dataValidationSemantics(group)
        && dataValidationSemantics(groupAtCandidate) === dataValidationSemantics(rule)
      ) {
        match = group;
        break;
      }
    }
    if (match) {
      match.ranges.push(...rule.ranges.map((range) => ({
        start: { ...range.start },
        end: { ...range.end },
      })));
    } else {
      sourceGroups.push(cloneDataValidationRule(rule));
      groups.set(rule.id, sourceGroups);
    }
  }
  return [...groups.values()].flatMap((sourceGroups) => sourceGroups.map((rule) => ({
    ...rule,
    ranges: coalesceCellCoords(rule.ranges.map((range) => normalizeBounds(range).topLeft)),
  })));
}

function translateConditionalFormatRule(
  rule: ConditionalFormatRule,
  ranges: SelectionRange[],
): ConditionalFormatRule {
  const sourceAnchor = normalizeBounds(rule.ranges[0]!).topLeft;
  const targetAnchor = normalizeBounds(ranges[0]!).topLeft;
  const cloned = cloneConditionalFormatRule(rule);
  const condition = rewriteConditionalFormatConditionFormulas(
    cloned.condition,
    (formula) => translateFormulaReferences(
      formula,
      targetAnchor.row - sourceAnchor.row,
      targetAnchor.col - sourceAnchor.col,
    ),
  );
  const { scope: _scope, ...transferable } = cloned;
  return { ...transferable, ranges, condition };
}

function conditionalFormatSemantics(rule: ConditionalFormatRule): string {
  return JSON.stringify({
    stopIfTrue: rule.stopIfTrue,
    condition: rule.condition,
    format: rule.format,
  });
}

function coalesceFillConditionalFormatRules(
  rules: readonly ConditionalFormatRule[],
): ConditionalFormatRule[] {
  const groups = new Map<string, ConditionalFormatRule[]>();
  for (const rule of rules) {
    const sourceGroups = groups.get(rule.id) ?? [];
    let match: ConditionalFormatRule | undefined;
    for (const group of sourceGroups) {
      const groupAnchor = normalizeBounds(group.ranges[0]!).topLeft;
      const candidateAnchor = normalizeBounds(rule.ranges[0]!).topLeft;
      const candidateAtGroup = translateConditionalFormatRule(rule, [{
        start: groupAnchor,
        end: groupAnchor,
      }]);
      const groupAtCandidate = translateConditionalFormatRule(group, [{
        start: candidateAnchor,
        end: candidateAnchor,
      }]);
      if (
        conditionalFormatSemantics(candidateAtGroup) === conditionalFormatSemantics(group)
        && conditionalFormatSemantics(groupAtCandidate) === conditionalFormatSemantics(rule)
      ) {
        match = group;
        break;
      }
    }
    if (match) {
      match.ranges.push(...rule.ranges.map((range) => ({
        start: { ...range.start },
        end: { ...range.end },
      })));
    } else {
      sourceGroups.push(cloneConditionalFormatRule(rule));
      groups.set(rule.id, sourceGroups);
    }
  }
  return [...groups.values()].flatMap((sourceGroups) => sourceGroups.map((rule) => ({
    ...rule,
    ranges: coalesceCellCoords(rule.ranges.map((range) => normalizeBounds(range).topLeft)),
  })));
}

/** Builds the shared Workbook-owned metadata half of a range fill. */
export function createWorkbookRangeFillMetadataPlan(
  sheet: Worksheet,
  mappings: readonly WorkbookRangeFillCellMapping[],
): WorkbookRangeFillMetadataPlan {
  const targetRanges = coalesceCellCoords(mappings.map(({ target }) => target));
  const borderPatches = mappings.flatMap(({ source, target }) => (
    createCopiedBorderPatches(sheet, source, target)
  ));

  const copiedValidationRules: DataValidationRule[] = [];
  const copiedConditionalFormats: ConditionalFormatRule[] = [];
  for (const { source, target } of mappings) {
    const validationRule = (sheet.dataValidationRules ?? []).find((rule) => (
      rule.ranges.some((range) => coordInRange(source, range))
    ));
    if (validationRule) {
      copiedValidationRules.push({
        ...reanchorValidationRule(validationRule, target),
        ranges: [{ start: { ...target }, end: { ...target } }],
      });
    }
    for (const rule of sheet.conditionalFormats ?? []) {
      if (!rule.ranges.some((range) => coordInRange(source, range))) continue;
      copiedConditionalFormats.push(translateConditionalFormatRule(rule, [{
        start: { ...target },
        end: { ...target },
      }]));
    }
  }

  const dataValidationRules = coalesceFillDataValidationRules(copiedValidationRules);
  const conditionalFormats = coalesceFillConditionalFormatRules(copiedConditionalFormats)
    .sort((left, right) => left.priority - right.priority);
  return {
    borderPatches,
    conditionalFormats,
    dataValidationRules,
    targetCoords: mappings.map(({ target }) => ({ ...target })),
    targetRanges,
  };
}

function createSeriesCellWrite(
  sheet: Worksheet,
  sheetId: string,
  sourceCoord: CellCoord,
  target: CellCoord,
  input: string,
): CellWrite | null {
  const source = sheet.cells[cellKey(sourceCoord.row, sourceCoord.col)];
  return {
    kind: "input",
    sheetId,
    row: target.row,
    col: target.col,
    input,
    mutation: {
      operation: "fillSeries",
      ...(source ? { source: cloneWorkbookCell(source) } : {}),
    },
  };
}

/** Builds one workbook-owned fill transaction without mutating session state. */
export function createWorkbookFillPlan({
  dateOrderPreference,
  locale,
  numericBackend,
  options,
  range,
  sheet,
  sheetId,
}: WorkbookFillPlanOptions): WorkbookFillPlan {
  if (!Number.isFinite(options.kind === "series" ? options.step : 1)) {
    return { borderPatches: [], metadataPlan: emptyRangeFillMetadataPlan(), targetCoords: [], writes: [] };
  }
  if (options.kind === "series" && options.step === 0) {
    return { borderPatches: [], metadataPlan: emptyRangeFillMetadataPlan(), targetCoords: [], writes: [] };
  }
  if (
    options.kind === "series"
    && (options.seriesType === "date"
      || options.seriesType === "weekday"
      || options.seriesType === "month")
    && !Number.isSafeInteger(options.step)
  ) {
    return { borderPatches: [], metadataPlan: emptyRangeFillMetadataPlan(), targetCoords: [], writes: [] };
  }

  const bounds = normalizeBounds(range);
  const writes: CellWrite[] = [];
  const targetCoords: CellCoord[] = [];
  const mappings: WorkbookRangeFillCellMapping[] = [];
  for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
      const target = { row, col };
      if (isSourceEdge(target, bounds, options.direction)) continue;
      const sourceCoord = sourceCoordForTarget(target, bounds, options.direction);
      let write: CellWrite | null;
      if (options.kind === "copy") {
        targetCoords.push(target);
        mappings.push({ source: sourceCoord, target });
        write = createCopiedCellWrite(sheet, sheetId, sourceCoord, target);
      } else {
        const source = sheet.cells[cellKey(sourceCoord.row, sourceCoord.col)];
        const distance = distanceFromSourceEdge(target, bounds, options.direction);
        const input = createSeriesInput(
          source,
          distance,
          options,
          numericBackend,
          locale,
          dateOrderPreference,
        );
        if (input === null) continue;
        targetCoords.push(target);
        mappings.push({ source: sourceCoord, target });
        write = createSeriesCellWrite(
          sheet,
          sheetId,
          sourceCoord,
          target,
          input,
        );
      }
      if (write) writes.push(write);
    }
  }
  const metadataPlan = createWorkbookRangeFillMetadataPlan(sheet, mappings);
  return {
    borderPatches: metadataPlan.borderPatches,
    metadataPlan,
    targetCoords,
    writes,
  };
}
