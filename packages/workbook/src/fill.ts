import { normalizeBounds } from "@msheet/core/bounds";
import {
  createBorderEdgeKey,
  getBorderContributionForOwner,
  getBorderEdgeOwnerForSide,
  getCellBorderEdgeRef,
  type BorderSide,
} from "@msheet/core/borders";
import { cellKey } from "@msheet/core/cell-address";
import { cloneCellFormat } from "@msheet/core/cell-format";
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
  CellFormat,
  DataValidationOperand,
  DataValidationRule,
  SelectionRange,
  Worksheet,
} from "@msheet/core/types";
import { translateFormulaReferences } from "@msheet/formula-language";
import type { BorderEdgePatch, CellWrite } from "./workbook-kernel-shared";
import { cloneDataValidationRule } from "./data-validation";
import { cloneCellCommentThread } from "./threaded-comments";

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

export interface WorkbookFillValidationPlan {
  rules: DataValidationRule[];
  targetRanges: SelectionRange[];
}

export interface WorkbookFillPlan {
  borderPatches: BorderEdgePatch[];
  targetCoords: CellCoord[];
  writes: CellWrite[];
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

function destinationLaneRange(
  source: CellCoord,
  bounds: ReturnType<typeof normalizeBounds>,
  direction: WorkbookFillDirection,
): SelectionRange {
  switch (direction) {
    case "down":
      return {
        start: { row: bounds.topLeft.row + 1, col: source.col },
        end: { row: bounds.bottomRight.row, col: source.col },
      };
    case "up":
      return {
        start: { row: bounds.topLeft.row, col: source.col },
        end: { row: bounds.bottomRight.row - 1, col: source.col },
      };
    case "right":
      return {
        start: { row: source.row, col: bounds.topLeft.col + 1 },
        end: { row: source.row, col: bounds.bottomRight.col },
      };
    case "left":
      return {
        start: { row: source.row, col: bounds.topLeft.col },
        end: { row: source.row, col: bounds.bottomRight.col - 1 },
      };
  }
}

function getEligibleLaneRanges(
  lane: SelectionRange,
  eligibleTargets: ReadonlySet<string>,
): SelectionRange[] {
  const bounds = normalizeBounds(lane);
  const vertical = bounds.topLeft.col === bounds.bottomRight.col;
  const start = vertical ? bounds.topLeft.row : bounds.topLeft.col;
  const end = vertical ? bounds.bottomRight.row : bounds.bottomRight.col;
  const ranges: SelectionRange[] = [];
  let runStart: number | null = null;
  for (let index = start; index <= end + 1; index += 1) {
    const row = vertical ? index : bounds.topLeft.row;
    const col = vertical ? bounds.topLeft.col : index;
    const eligible = index <= end && eligibleTargets.has(cellKey(row, col));
    if (eligible && runStart === null) runStart = index;
    if (eligible || runStart === null) continue;
    const runEnd = index - 1;
    ranges.push(vertical
      ? {
          start: { row: runStart, col: bounds.topLeft.col },
          end: { row: runEnd, col: bounds.topLeft.col },
        }
      : {
          start: { row: bounds.topLeft.row, col: runStart },
          end: { row: bounds.topLeft.row, col: runEnd },
        });
    runStart = null;
  }
  return ranges;
}

/** Copies source-edge validation semantics across the corresponding fill lanes. */
export function createWorkbookFillValidationPlan(
  sheet: Worksheet,
  range: SelectionRange,
  direction: WorkbookFillDirection,
  targetCoords: readonly CellCoord[],
): WorkbookFillValidationPlan {
  if (targetCoords.length === 0) return { rules: [], targetRanges: [] };
  const bounds = normalizeBounds(range);
  const eligibleTargets = new Set(targetCoords.map((coord) => cellKey(coord.row, coord.col)));
  const targetRanges: SelectionRange[] = [];
  const grouped = new Map<string, {
    anchor: CellCoord;
    ranges: SelectionRange[];
    rule: DataValidationRule;
  }>();
  const vertical = direction === "down" || direction === "up";
  const sourceStart = vertical ? bounds.topLeft.col : bounds.topLeft.row;
  const sourceEnd = vertical ? bounds.bottomRight.col : bounds.bottomRight.row;
  for (let index = sourceStart; index <= sourceEnd; index += 1) {
    const source = vertical
      ? {
          row: direction === "down" ? bounds.topLeft.row : bounds.bottomRight.row,
          col: index,
        }
      : {
          row: index,
          col: direction === "right" ? bounds.topLeft.col : bounds.bottomRight.col,
        };
    const laneRanges = getEligibleLaneRanges(
      destinationLaneRange(source, bounds, direction),
      eligibleTargets,
    );
    if (laneRanges.length === 0) continue;
    targetRanges.push(...laneRanges);
    const rule = (sheet.dataValidationRules ?? []).find((candidate) => (
      candidate.ranges.some((candidateRange) => {
        const candidateBounds = normalizeBounds(candidateRange);
        return source.row >= candidateBounds.topLeft.row
          && source.row <= candidateBounds.bottomRight.row
          && source.col >= candidateBounds.topLeft.col
          && source.col <= candidateBounds.bottomRight.col;
      })
    ));
    if (!rule) continue;
    const laneAnchor = normalizeBounds(laneRanges[0]!).topLeft;
    const existing = grouped.get(rule.id);
    if (existing) {
      existing.ranges.push(...laneRanges);
    } else {
      grouped.set(rule.id, { anchor: laneAnchor, ranges: laneRanges, rule });
    }
  }

  return {
    targetRanges,
    rules: [...grouped.values()].map(({ anchor, ranges, rule }) => ({
      ...reanchorValidationRule(rule, anchor),
      ranges,
    })),
  };
}

function formatsEqual(a: CellFormat | undefined, b: CellFormat | undefined): boolean {
  return JSON.stringify(a ?? null) === JSON.stringify(b ?? null);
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
  const metadataEqual = JSON.stringify({
    hyperlink: existing?.hyperlink ?? null,
    note: existing?.note ?? null,
    commentThread: existing?.commentThread ?? null,
  }) === JSON.stringify({
    hyperlink: source.hyperlink ?? null,
    note: source.note ?? null,
    commentThread: source.commentThread ?? null,
  });
  if (
    existing?.input === input
    && formatsEqual(existing.format, source.format)
    && metadataEqual
  ) {
    return null;
  }

  return {
    kind: "input",
    sheetId,
    row: target.row,
    col: target.col,
    input,
    format: cloneCellFormat(source.format),
    hyperlink: source.hyperlink?.kind === "range"
      ? {
          ...source.hyperlink,
          range: {
            start: { ...source.hyperlink.range.start },
            end: { ...source.hyperlink.range.end },
          },
        }
      : source.hyperlink ? { ...source.hyperlink } : null,
    note: source.note ? { ...source.note } : null,
    commentThread: source.commentThread
      ? cloneCellCommentThread(source.commentThread)
      : null,
    ...(isFormulaInput(source.input) ? { formulaMode: "canonical" as const } : {}),
  };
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

function createSeriesCellWrite(
  sheet: Worksheet,
  sheetId: string,
  sourceCoord: CellCoord,
  target: CellCoord,
  input: string,
): CellWrite | null {
  const source = sheet.cells[cellKey(sourceCoord.row, sourceCoord.col)];
  const existing = sheet.cells[cellKey(target.row, target.col)];
  if (existing?.input === input && formatsEqual(existing.format, source?.format)) return null;
  return {
    kind: "input",
    sheetId,
    row: target.row,
    col: target.col,
    input,
    format: cloneCellFormat(source?.format),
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
    return { borderPatches: [], targetCoords: [], writes: [] };
  }
  if (options.kind === "series" && options.step === 0) {
    return { borderPatches: [], targetCoords: [], writes: [] };
  }
  if (
    options.kind === "series"
    && (options.seriesType === "date"
      || options.seriesType === "weekday"
      || options.seriesType === "month")
    && !Number.isSafeInteger(options.step)
  ) {
    return { borderPatches: [], targetCoords: [], writes: [] };
  }

  const bounds = normalizeBounds(range);
  const borderPatches: BorderEdgePatch[] = [];
  const writes: CellWrite[] = [];
  const targetCoords: CellCoord[] = [];
  for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
      const target = { row, col };
      if (isSourceEdge(target, bounds, options.direction)) continue;
      const sourceCoord = sourceCoordForTarget(target, bounds, options.direction);
      let write: CellWrite | null;
      if (options.kind === "copy") {
        targetCoords.push(target);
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
        write = createSeriesCellWrite(
          sheet,
          sheetId,
          sourceCoord,
          target,
          input,
        );
      }
      borderPatches.push(...createCopiedBorderPatches(sheet, sourceCoord, target));
      if (write) writes.push(write);
    }
  }
  return { borderPatches, targetCoords, writes };
}
