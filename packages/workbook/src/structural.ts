import {
  cloneConditionalFormatRule,
  cloneConditionalFormatRules,
  normalizeConditionalFormatRules,
} from "@msheet/conditional-formatting";
import { cellKey, colToLetter, letterToCol, parseKey } from "@msheet/core/cell-address";
import { ErrorType } from "@msheet/core/errors";
import type {
  BorderEdge,
  CellCoord,
  CellData,
  CellRef,
  ChartCellReference,
  ChartRangeReference,
  ChartTextSpec,
  NamedRange,
  SelectionRange,
  SheetObject,
  SpreadsheetTable,
  ConditionalFormatRule,
  Worksheet,
  WorksheetFilter,
  WorksheetFilterCriterion,
  WorksheetFilterSort,
  WorksheetOutlineGroup,
} from "@msheet/core/types";
import {
  cloneWorksheetOutlineGroups,
  sortWorksheetOutlineGroups,
} from "@msheet/core/worksheet-outline";
import { cloneFilterCriterion, cloneWorksheetFilter } from "@msheet/core/worksheet-filters";
import {
  getFormulaInputParts,
  type FormulaFunctionRegistry,
} from "@msheet/formula-language";
import { tokenize } from "@msheet/formula/tokenizer";
import { TokenType } from "@msheet/formula/tokens";
import {
  cloneBorderEdges,
  createBorderEdgeKey,
  getBorderContributionForOwner,
  getBorderEdgeOwnerForSide,
  getCellBorderEdgeRef,
  parseBorderEdgeKey,
  withBorderEdgeContribution,
  type BorderSide,
} from "@msheet/core/borders";
import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import {
  cloneSheetObject,
} from "@msheet/core/sheet-objects";
import { parseInput } from "./recalc";
import {
  cloneWorksheetPrintSettings,
  normalizeWorksheetPrintSettings,
} from "./print-settings";
import {
  cloneWorksheetProtection,
  normalizeWorksheetProtection,
} from "./protection";
import {
  rewriteDataValidationConditionFormulas,
  transformDataValidationRanges,
  transformDataValidationSourceRanges,
} from "./data-validation";
import {
  cloneWorkbookCell,
  projectWorkbookCellMutation,
} from "./cell-transfer";
import { rewriteConditionalFormatConditionFormulas } from "./conditional-format-formulas";

export type StructuralEditAxis = "row" | "column";
export type StructuralEditKind = "insert" | "delete";

export interface StructuralEdit {
  axis: StructuralEditAxis;
  kind: StructuralEditKind;
  start: number;
  count: number;
  limit: number;
  targetSheetId: string;
  targetSheetName: string;
  /**
   * Limits a structural edit to a lane on the opposite axis. Omitted for
   * whole-row and whole-column edits. A row edit uses column indexes here;
   * a column edit uses row indexes.
   */
  orthogonalStart?: number;
  orthogonalEnd?: number;
}

interface ParsedCellRefToken extends CellRef {}

interface StructuralFormulaOptions {
  hostSheetName: string;
  targetSheetName: string;
  axis: StructuralEditAxis;
  kind: StructuralEditKind;
  start: number;
  count: number;
  limit: number;
  orthogonalStart?: number;
  orthogonalEnd?: number;
  locale?: string;
  decimalSeparator?: string;
  onInvalidatedReference?: () => void;
  onPartiallyAffectedRange?: () => void;
}

function areSameSheetNames(left: string, right: string): boolean {
  return left.trim().toUpperCase() === right.trim().toUpperCase();
}

function hasOrthogonalSpan(
  edit: StructuralEdit,
): edit is StructuralEdit & { orthogonalStart: number; orthogonalEnd: number } {
  return edit.orthogonalStart !== undefined && edit.orthogonalEnd !== undefined;
}

function getCoordOrthogonalValue(coord: CellCoord, axis: StructuralEditAxis): number {
  return axis === "row" ? coord.col : coord.row;
}

function isCoordInStructuralLane(coord: CellCoord, edit: StructuralEdit): boolean {
  if (!hasOrthogonalSpan(edit)) return true;
  const value = getCoordOrthogonalValue(coord, edit.axis);
  return value >= edit.orthogonalStart && value <= edit.orthogonalEnd;
}

function getBoundsOrthogonalRange(
  bounds: RectBounds,
  axis: StructuralEditAxis,
): { start: number; end: number } {
  return axis === "row"
    ? { start: bounds.topLeft.col, end: bounds.bottomRight.col }
    : { start: bounds.topLeft.row, end: bounds.bottomRight.row };
}

function getStructuralLaneRelation(
  bounds: RectBounds,
  edit: StructuralEdit,
): "outside" | "contained" | "partial" {
  if (!hasOrthogonalSpan(edit)) return "contained";
  const orthogonal = getBoundsOrthogonalRange(bounds, edit.axis);
  if (
    orthogonal.end < edit.orthogonalStart
    || orthogonal.start > edit.orthogonalEnd
  ) {
    return "outside";
  }
  return orthogonal.start >= edit.orthogonalStart
    && orthogonal.end <= edit.orthogonalEnd
    ? "contained"
    : "partial";
}

function isBoundsAffectedByStructuralEdit(
  bounds: RectBounds,
  edit: StructuralEdit,
): boolean {
  if (getStructuralLaneRelation(bounds, edit) === "outside") return false;
  const axisEnd = getCoordAxisValue(bounds.bottomRight, edit.axis);
  return axisEnd >= edit.start;
}

function getCoordAxisValue(coord: CellCoord, axis: StructuralEditAxis): number {
  return axis === "row" ? coord.row : coord.col;
}

function setCoordAxisValue(
  coord: CellCoord,
  axis: StructuralEditAxis,
  value: number,
): CellCoord {
  return axis === "row"
    ? { row: value, col: coord.col }
    : { row: coord.row, col: value };
}

function transformCellIndex(index: number, edit: StructuralEdit): number | null {
  if (edit.kind === "insert") {
    if (index < edit.start) return index;
    const nextIndex = index + edit.count;
    return nextIndex < edit.limit ? nextIndex : null;
  }

  const end = edit.start + edit.count - 1;
  if (index < edit.start) return index;
  if (index <= end) return null;
  return index - edit.count;
}

function transformCoord(coord: CellCoord, edit: StructuralEdit): CellCoord | null {
  if (!isCoordInStructuralLane(coord, edit)) return { ...coord };
  const nextIndex = transformCellIndex(getCoordAxisValue(coord, edit.axis), edit);
  if (nextIndex === null) return null;
  return setCoordAxisValue(coord, edit.axis, nextIndex);
}

function projectRangeIndices(
  start: number,
  end: number,
  edit: StructuralEdit,
): { start: number; end: number } | null {
  const min = Math.min(start, end);
  const max = Math.max(start, end);
  const survivors: number[] = [];

  for (let index = min; index <= max; index += 1) {
    const transformed = transformCellIndex(index, edit);
    if (transformed !== null) {
      survivors.push(transformed);
    }
  }

  if (survivors.length === 0) return null;

  return start <= end
    ? {
        start: survivors[0]!,
        end: survivors[survivors.length - 1]!,
      }
    : {
        start: survivors[survivors.length - 1]!,
        end: survivors[0]!,
      };
}

function transformBounds(bounds: RectBounds, edit: StructuralEdit): RectBounds | null {
  const relation = getStructuralLaneRelation(bounds, edit);
  if (relation === "outside") {
    return {
      topLeft: { ...bounds.topLeft },
      bottomRight: { ...bounds.bottomRight },
    };
  }
  const startIndex = getCoordAxisValue(bounds.topLeft, edit.axis);
  const endIndex = getCoordAxisValue(bounds.bottomRight, edit.axis);
  const nextIndices = projectRangeIndices(startIndex, endIndex, edit);
  if (!nextIndices) {
    if (relation === "contained") return null;
    return {
      topLeft: { ...bounds.topLeft },
      bottomRight: { ...bounds.bottomRight },
    };
  }

  const projected = relation === "partial"
    ? {
        start: Math.min(startIndex, endIndex, nextIndices.start, nextIndices.end),
        end: Math.max(startIndex, endIndex, nextIndices.start, nextIndices.end),
      }
    : nextIndices;

  return edit.axis === "row"
    ? {
        topLeft: { row: projected.start, col: bounds.topLeft.col },
        bottomRight: { row: projected.end, col: bounds.bottomRight.col },
      }
    : {
        topLeft: { row: bounds.topLeft.row, col: projected.start },
        bottomRight: { row: bounds.bottomRight.row, col: projected.end },
      };
}

function transformIndexedMap<T>(
  source: Record<number, T> | undefined,
  edit: StructuralEdit,
): Record<number, T> {
  const next: Record<number, T> = {};
  if (!source) return next;
  for (const [key, value] of Object.entries(source)) {
    const transformed = transformCellIndex(Number.parseInt(key, 10), edit);
    if (transformed === null) continue;
    next[transformed] = value;
  }
  return next;
}

function parseCellRefToken(token: string): ParsedCellRefToken | null {
  const match = token.match(/^(\$?)([A-Z]+)(\$?)(\d+)$/i);
  if (!match) return null;

  return {
    absCol: match[1] === "$",
    col: letterToCol(match[2].toUpperCase()),
    absRow: match[3] === "$",
    row: Number.parseInt(match[4], 10) - 1,
  };
}

function formatCellRefToken(ref: ParsedCellRefToken): string {
  return `${ref.absCol ? "$" : ""}${colToLetter(ref.col)}${ref.absRow ? "$" : ""}${ref.row + 1}`;
}

function transformRef(ref: ParsedCellRefToken, edit: StructuralEdit): ParsedCellRefToken | null {
  const coord = { row: ref.row, col: ref.col };
  if (!isCoordInStructuralLane(coord, edit)) return { ...ref };
  const next = transformCellIndex(edit.axis === "row" ? ref.row : ref.col, edit);
  if (next === null) return null;

  return edit.axis === "row"
    ? { ...ref, row: next }
    : { ...ref, col: next };
}

function transformRangeRefs(
  startRef: ParsedCellRefToken,
  endRef: ParsedCellRefToken,
  edit: StructuralEdit,
): { start: ParsedCellRefToken; end: ParsedCellRefToken } | null {
  const bounds = normalizeBounds({
    topLeft: { row: startRef.row, col: startRef.col },
    bottomRight: { row: endRef.row, col: endRef.col },
  });
  const transformed = transformBounds(bounds, edit);
  if (!transformed) return null;

  const rowForward = startRef.row <= endRef.row;
  const colForward = startRef.col <= endRef.col;
  return {
    start: {
      ...startRef,
      row: rowForward ? transformed.topLeft.row : transformed.bottomRight.row,
      col: colForward ? transformed.topLeft.col : transformed.bottomRight.col,
    },
    end: {
      ...endRef,
      row: rowForward ? transformed.bottomRight.row : transformed.topLeft.row,
      col: colForward ? transformed.bottomRight.col : transformed.topLeft.col,
    },
  };
}

function reportPartiallyAffectedRange(
  startRef: ParsedCellRefToken,
  endRef: ParsedCellRefToken,
  edit: StructuralEdit,
  options: StructuralFormulaOptions,
): void {
  const bounds = normalizeBounds({
    start: { row: startRef.row, col: startRef.col },
    end: { row: endRef.row, col: endRef.col },
  });
  if (
    getStructuralLaneRelation(bounds, edit) === "partial"
    && isBoundsAffectedByStructuralEdit(bounds, edit)
  ) {
    options.onPartiallyAffectedRange?.();
  }
}

function rewriteFormulaForStructuralEdit(
  input: string,
  options: StructuralFormulaOptions,
): string {
  const formula = getFormulaInputParts(input);
  if (!formula) return input;

  let tokens;
  try {
    tokens = tokenize(formula.expression, { decimalSeparator: "." });
  } catch {
    return input;
  }

  const edit: StructuralEdit = {
    axis: options.axis,
    kind: options.kind,
    start: options.start,
    count: options.count,
    limit: options.limit,
    targetSheetId: "",
    targetSheetName: options.targetSheetName,
    ...(options.orthogonalStart !== undefined
      ? { orthogonalStart: options.orthogonalStart }
      : {}),
    ...(options.orthogonalEnd !== undefined
      ? { orthogonalEnd: options.orthogonalEnd }
      : {}),
  };
  const body = formula.expression;
  const prefix = input.slice(0, formula.prefixIndex + 1);
  let cursor = 0;
  let changed = false;
  let result = "";

  for (let index = 0; index < tokens.length; index += 1) {
    const token = tokens[index];
    if (token.type === TokenType.EOF) break;

    if (
      token.type === TokenType.Identifier
      && tokens[index + 1]?.type === TokenType.Exclamation
      && tokens[index + 2]?.type === TokenType.CellRef
    ) {
      const firstRefToken = tokens[index + 2]!;
      const isCompactRange =
        tokens[index + 3]?.type === TokenType.Colon
        && tokens[index + 4]?.type === TokenType.CellRef;
      const isRepeatedQualifiedRange =
        tokens[index + 3]?.type === TokenType.Colon
        && tokens[index + 4]?.type === TokenType.Identifier
        && tokens[index + 5]?.type === TokenType.Exclamation
        && tokens[index + 6]?.type === TokenType.CellRef;

      if (isRepeatedQualifiedRange) {
        const secondSheetToken = tokens[index + 4]!;
        const secondRefToken = tokens[index + 6]!;
        const sameEndpointSheet = areSameSheetNames(
          token.value,
          secondSheetToken.value,
        );
        const applies = sameEndpointSheet
          && areSameSheetNames(token.value, options.targetSheetName);
        if (!applies) {
          // A repeated qualifier is one range owner. In particular, never
          // rewrite only the target-sheet endpoint of a mixed-sheet range.
          index += 6;
          continue;
        }

        const firstRef = parseCellRefToken(firstRefToken.value);
        const secondRef = parseCellRefToken(secondRefToken.value);
        if (!firstRef || !secondRef) {
          index += 6;
          continue;
        }
        reportPartiallyAffectedRange(firstRef, secondRef, edit, options);
        const nextRange = transformRangeRefs(firstRef, secondRef, edit);
        if (!nextRange) {
          options.onInvalidatedReference?.();
          result += body.slice(cursor, token.position);
          result += ErrorType.REF;
          cursor = secondRefToken.position + secondRefToken.value.length;
          changed = true;
        } else {
          const nextStart = formatCellRefToken(nextRange.start);
          const nextEnd = formatCellRefToken(nextRange.end);
          result += body.slice(cursor, firstRefToken.position);
          result += nextStart;
          cursor = firstRefToken.position + firstRefToken.value.length;
          result += body.slice(cursor, secondRefToken.position);
          result += nextEnd;
          cursor = secondRefToken.position + secondRefToken.value.length;
          changed ||= nextStart !== firstRefToken.value || nextEnd !== secondRefToken.value;
        }
        index += 6;
        continue;
      }

      const applies = areSameSheetNames(token.value, options.targetSheetName);
      if (!applies) {
        index += isCompactRange ? 4 : 2;
        continue;
      }

      const firstRef = parseCellRefToken(firstRefToken.value);
      if (!firstRef) {
        index += isCompactRange ? 4 : 2;
        continue;
      }

      if (isCompactRange) {
        const secondRefToken = tokens[index + 4]!;
        const secondRef = parseCellRefToken(secondRefToken.value);
        if (!secondRef) {
          index += 4;
          continue;
        }

        reportPartiallyAffectedRange(firstRef, secondRef, edit, options);
        const nextRange = transformRangeRefs(firstRef, secondRef, edit);
        if (!nextRange) {
          options.onInvalidatedReference?.();
          result += body.slice(cursor, token.position);
          result += ErrorType.REF;
          cursor = secondRefToken.position + secondRefToken.value.length;
          changed = true;
        } else {
          const nextStart = formatCellRefToken(nextRange.start);
          const nextEnd = formatCellRefToken(nextRange.end);
          result += body.slice(cursor, firstRefToken.position);
          result += nextStart;
          cursor = firstRefToken.position + firstRefToken.value.length;
          result += body.slice(cursor, secondRefToken.position);
          result += nextEnd;
          cursor = secondRefToken.position + secondRefToken.value.length;
          changed ||= nextStart !== firstRefToken.value || nextEnd !== secondRefToken.value;
        }
        index += 4;
        continue;
      }

      const nextRef = transformRef(firstRef, edit);
      if (!nextRef) options.onInvalidatedReference?.();
      result += body.slice(cursor, nextRef ? firstRefToken.position : token.position);
      result += nextRef ? formatCellRefToken(nextRef) : ErrorType.REF;
      cursor = firstRefToken.position + firstRefToken.value.length;
      changed ||= !nextRef || formatCellRefToken(nextRef) !== firstRefToken.value;
      index += 2;
      continue;
    }

    if (token.type !== TokenType.CellRef) continue;
    if (tokens[index - 1]?.type === TokenType.Exclamation) continue;

    const applies = areSameSheetNames(
      options.hostSheetName,
      options.targetSheetName,
    );
    const isCompactRange =
      tokens[index + 1]?.type === TokenType.Colon
      && tokens[index + 2]?.type === TokenType.CellRef;
    const isQualifiedEndRange =
      tokens[index + 1]?.type === TokenType.Colon
      && tokens[index + 2]?.type === TokenType.Identifier
      && tokens[index + 3]?.type === TokenType.Exclamation
      && tokens[index + 4]?.type === TokenType.CellRef;
    if (isQualifiedEndRange) {
      // Treat the full expression as one range. A different endpoint sheet is
      // intentionally preserved because transforming one side would corrupt
      // the owner's semantics.
      const secondSheetToken = tokens[index + 2]!;
      if (!areSameSheetNames(options.hostSheetName, secondSheetToken.value)) {
        index += 4;
        continue;
      }
      const secondRefToken = tokens[index + 4]!;
      const firstRef = parseCellRefToken(token.value);
      const secondRef = parseCellRefToken(secondRefToken.value);
      if (!applies || !firstRef || !secondRef) {
        index += 4;
        continue;
      }
      reportPartiallyAffectedRange(firstRef, secondRef, edit, options);
      const nextRange = transformRangeRefs(firstRef, secondRef, edit);
      if (!nextRange) {
        options.onInvalidatedReference?.();
        result += body.slice(cursor, token.position);
        result += ErrorType.REF;
        cursor = secondRefToken.position + secondRefToken.value.length;
        changed = true;
      } else {
        const nextStart = formatCellRefToken(nextRange.start);
        const nextEnd = formatCellRefToken(nextRange.end);
        result += body.slice(cursor, token.position);
        result += nextStart;
        cursor = token.position + token.value.length;
        result += body.slice(cursor, secondRefToken.position);
        result += nextEnd;
        cursor = secondRefToken.position + secondRefToken.value.length;
        changed ||= nextStart !== token.value || nextEnd !== secondRefToken.value;
      }
      index += 4;
      continue;
    }
    if (!applies) {
      if (isCompactRange) {
        index += 2;
      }
      continue;
    }

    const firstRef = parseCellRefToken(token.value);
    if (!firstRef) {
      if (isCompactRange) {
        index += 2;
      }
      continue;
    }

    if (isCompactRange) {
      const secondRefToken = tokens[index + 2]!;
      const secondRef = parseCellRefToken(secondRefToken.value);
      if (!secondRef) {
        index += 2;
        continue;
      }

      reportPartiallyAffectedRange(firstRef, secondRef, edit, options);
      const nextRange = transformRangeRefs(firstRef, secondRef, edit);
      if (!nextRange) {
        options.onInvalidatedReference?.();
        result += body.slice(cursor, token.position);
        result += ErrorType.REF;
        cursor = secondRefToken.position + secondRefToken.value.length;
        changed = true;
      } else {
        const nextStart = formatCellRefToken(nextRange.start);
        const nextEnd = formatCellRefToken(nextRange.end);
        result += body.slice(cursor, token.position);
        result += nextStart;
        cursor = token.position + token.value.length;
        result += body.slice(cursor, secondRefToken.position);
        result += nextEnd;
        cursor = secondRefToken.position + secondRefToken.value.length;
        changed ||= nextStart !== token.value || nextEnd !== secondRefToken.value;
      }
      index += 2;
      continue;
    }

    const nextRef = transformRef(firstRef, edit);
    if (!nextRef) options.onInvalidatedReference?.();
    result += body.slice(cursor, token.position);
    result += nextRef ? formatCellRefToken(nextRef) : ErrorType.REF;
    cursor = token.position + token.value.length;
    changed ||= !nextRef || formatCellRefToken(nextRef) !== token.value;
  }

  if (!changed) return input;

  result += body.slice(cursor);
  return `${prefix}${result}`;
}

/** Rewrites formula references for one already-authorized structural edit. */
export function rewriteFormulaReferencesForStructuralEdit(
  input: string,
  edit: StructuralEdit,
  hostSheetName: string,
  options: Pick<StructuralFormulaOptions, "locale" | "decimalSeparator"> = {},
): string {
  return rewriteFormulaForStructuralEdit(input, {
    hostSheetName,
    targetSheetName: edit.targetSheetName,
    axis: edit.axis,
    kind: edit.kind,
    start: edit.start,
    count: edit.count,
    limit: edit.limit,
    ...(edit.orthogonalStart !== undefined
      ? { orthogonalStart: edit.orthogonalStart }
      : {}),
    ...(edit.orthogonalEnd !== undefined
      ? { orthogonalEnd: edit.orthogonalEnd }
      : {}),
    ...options,
  });
}

/**
 * Reports whether an already-authorized structural edit would invalidate a
 * parsed formula reference. This consumes the same token traversal as the
 * structural rewriter, so existing error literals and unparsed text do not
 * count as newly-invalidated references.
 */
export function formulaHasReferencesInvalidatedByStructuralEdit(
  input: string,
  edit: StructuralEdit,
  hostSheetName: string,
  options: Pick<StructuralFormulaOptions, "locale" | "decimalSeparator"> = {},
): boolean {
  let invalidated = false;
  rewriteFormulaForStructuralEdit(input, {
    hostSheetName,
    targetSheetName: edit.targetSheetName,
    axis: edit.axis,
    kind: edit.kind,
    start: edit.start,
    count: edit.count,
    limit: edit.limit,
    ...(edit.orthogonalStart !== undefined
      ? { orthogonalStart: edit.orthogonalStart }
      : {}),
    ...(edit.orthogonalEnd !== undefined
      ? { orthogonalEnd: edit.orthogonalEnd }
      : {}),
    ...options,
    onInvalidatedReference: () => {
      invalidated = true;
    },
  });
  return invalidated;
}

/**
 * Reports a parsed range reference that only partly occupies a cell-shift
 * lane. Such an owner cannot be represented by one rectangle after the lane
 * moves, even though single-cell and fully-contained references remain exact.
 */
export function formulaHasRangesPartiallyAffectedByStructuralEdit(
  input: string,
  edit: StructuralEdit,
  hostSheetName: string,
  options: Pick<StructuralFormulaOptions, "locale" | "decimalSeparator"> = {},
): boolean {
  let partiallyAffected = false;
  rewriteFormulaForStructuralEdit(input, {
    hostSheetName,
    targetSheetName: edit.targetSheetName,
    axis: edit.axis,
    kind: edit.kind,
    start: edit.start,
    count: edit.count,
    limit: edit.limit,
    ...(edit.orthogonalStart !== undefined
      ? { orthogonalStart: edit.orthogonalStart }
      : {}),
    ...(edit.orthogonalEnd !== undefined
      ? { orthogonalEnd: edit.orthogonalEnd }
      : {}),
    ...options,
    onPartiallyAffectedRange: () => {
      partiallyAffected = true;
    },
  });
  return partiallyAffected;
}

/** Projects one reference range through a structural edit. */
export function transformRangeForStructuralEdit(
  range: SelectionRange,
  edit: StructuralEdit,
): SelectionRange | null {
  const transformed = transformBounds(normalizeBounds(range), edit);
  return transformed
    ? {
        start: { ...transformed.topLeft },
        end: { ...transformed.bottomRight },
      }
    : null;
}

function transformSheetCells(
  sheet: Worksheet,
  edit: StructuralEdit,
): Record<string, CellData> {
  const next: Record<string, CellData> = {};

  for (const [key, cell] of Object.entries(sheet.cells)) {
    const transformed = transformCoord(parseKey(key), edit);
    if (!transformed) continue;
    next[cellKey(transformed.row, transformed.col)] = projectWorkbookCellMutation(
      "structural",
      { source: cell },
    ) as CellData;
  }

  return next;
}

function transformNamedRange(
  namedRange: NamedRange,
  edit: StructuralEdit,
): NamedRange {
  if (namedRange.refersTo) {
    const baseCell = namedRange.baseCell ?? namedRange.start;
    const nextBaseCell = namedRange.sheetId === edit.targetSheetId
      ? transformCoord(baseCell, edit) ?? baseCell
      : baseCell;
    return {
      ...namedRange,
      sheetId: namedRange.sheetId,
      start: { ...nextBaseCell },
      end: { ...nextBaseCell },
      baseCell: { ...nextBaseCell },
    };
  }
  if (namedRange.referenceError) {
    return {
      ...namedRange,
      start: { ...namedRange.start },
      end: { ...namedRange.end },
    };
  }
  if (namedRange.sheetId !== edit.targetSheetId) {
    return {
      ...namedRange,
      start: { ...namedRange.start },
      end: { ...namedRange.end },
    };
  }

  const nextBounds = transformBounds(normalizeBounds(namedRange), edit);
  if (!nextBounds) {
    return {
      ...namedRange,
      start: { ...namedRange.start },
      end: { ...namedRange.end },
      referenceError: ErrorType.REF,
    };
  }

  return {
    ...namedRange,
    start: { ...nextBounds.topLeft },
    end: { ...nextBounds.bottomRight },
  };
}

function transformChartRangeReference(
  reference: ChartRangeReference | undefined,
  edit: StructuralEdit,
): ChartRangeReference | undefined {
  if (!reference) return undefined;
  if (reference.sheetId !== edit.targetSheetId) {
    return {
      ...reference,
      range: {
        start: { ...reference.range.start },
        end: { ...reference.range.end },
      },
    };
  }

  const nextBounds = transformBounds(normalizeBounds(reference.range), edit);
  return nextBounds
    ? {
        ...reference,
        range: {
          start: { ...nextBounds.topLeft },
          end: { ...nextBounds.bottomRight },
        },
      }
    : undefined;
}

function transformChartCellReference(
  reference: ChartCellReference | undefined,
  edit: StructuralEdit,
): ChartCellReference | undefined {
  if (!reference) return undefined;
  if (reference.sheetId !== edit.targetSheetId) {
    return {
      ...reference,
      cell: { ...reference.cell },
    };
  }

  const cell = transformCoord(reference.cell, edit);
  return cell ? { ...reference, cell } : undefined;
}

function transformChartTextSpec(
  text: ChartTextSpec | undefined,
  edit: StructuralEdit,
): ChartTextSpec | undefined {
  if (!text) return undefined;
  return {
    ...text,
    source: transformChartCellReference(text.source, edit),
  };
}

function transformSheetObject(
  object: SheetObject,
  edit: StructuralEdit,
  tables?: Record<string, SpreadsheetTable>,
  nextTables?: Record<string, SpreadsheetTable>,
): SheetObject | null {
  const nextObject = cloneSheetObject(object);
  if (object.sheetId === edit.targetSheetId) {
    let cell = transformCoord(object.anchor.cell, edit);
    if (!cell && object.kind === "slicer") {
      const remaining = Math.max(1, edit.limit - edit.count);
      cell = edit.axis === "row"
        ? { row: Math.min(edit.start, remaining - 1), col: object.anchor.cell.col }
        : { row: object.anchor.cell.row, col: Math.min(edit.start, remaining - 1) };
    }
    if (!cell) return null;
    nextObject.anchor = {
      ...nextObject.anchor,
      cell,
    };
  }

  if (
    nextObject.kind === "chart"
    && nextObject.chart?.source?.kind === "range"
    && nextObject.chart.source.sheetId === edit.targetSheetId
  ) {
    const source = nextObject.chart.source;
    const transformed = transformChartRangeReference(source, edit);
    nextObject.chart = {
      ...nextObject.chart,
      source: transformed
        ? {
            ...source,
            range: transformed.range,
          }
        : undefined,
    };
  }

  if (
    nextObject.kind === "chart"
    && nextObject.chart?.source?.kind === "table"
    && tables
    && nextTables
    && tables[nextObject.chart.source.tableId]
  ) {
    const source = nextObject.chart.source;
    const nextTable = nextTables[source.tableId];
    if (!nextTable) {
      nextObject.chart = {
        ...nextObject.chart,
        source: undefined,
      };
    } else if (source.columnIds) {
      const survivingColumnIds = new Set(nextTable.columns.map((column) => column.id));
      const columnIds = source.columnIds.filter((columnId) => survivingColumnIds.has(columnId));
      nextObject.chart = {
        ...nextObject.chart,
        source: source.columnIds.length > 0 && columnIds.length === 0
          ? undefined
          : { ...source, columnIds },
      };
    }
  }

  if (
    nextObject.kind === "chart"
    && nextObject.chart?.categorySource?.sheetId === edit.targetSheetId
  ) {
    nextObject.chart = {
      ...nextObject.chart,
      categorySource: transformChartRangeReference(nextObject.chart.categorySource, edit),
    };
  }

  if (nextObject.kind === "chart" && nextObject.chart?.series) {
    const series = nextObject.chart.series.flatMap((item) => {
      const nextSeries = { ...item };
      if (nextSeries.valuesSource?.sheetId === edit.targetSheetId) {
        const valuesSource = transformChartRangeReference(nextSeries.valuesSource, edit);
        if (!valuesSource) return [];
        nextSeries.valuesSource = valuesSource;
      }
      nextSeries.bubbleSizeSource = transformChartRangeReference(
        nextSeries.bubbleSizeSource,
        edit,
      );
      nextSeries.nameSource = transformChartCellReference(nextSeries.nameSource, edit);
      nextSeries.xValuesSource = transformChartRangeReference(nextSeries.xValuesSource, edit);
      return [nextSeries];
    });
    nextObject.chart = {
      ...nextObject.chart,
      series,
    };
  }

  if (nextObject.kind === "chart" && nextObject.chart?.titleOptions) {
    nextObject.chart = {
      ...nextObject.chart,
      titleOptions: {
        ...nextObject.chart.titleOptions,
        source: transformChartCellReference(nextObject.chart.titleOptions.source, edit),
      },
    };
  }

  if (nextObject.kind === "chart" && nextObject.chart?.axes) {
    nextObject.chart = {
      ...nextObject.chart,
      axes: {
        primaryCategory: nextObject.chart.axes.primaryCategory
          ? {
              ...nextObject.chart.axes.primaryCategory,
              title: transformChartTextSpec(
                nextObject.chart.axes.primaryCategory.title,
                edit,
              ),
            }
          : undefined,
        primaryValue: nextObject.chart.axes.primaryValue
          ? {
              ...nextObject.chart.axes.primaryValue,
              title: transformChartTextSpec(nextObject.chart.axes.primaryValue.title, edit),
            }
          : undefined,
        secondaryCategory: nextObject.chart.axes.secondaryCategory
          ? {
              ...nextObject.chart.axes.secondaryCategory,
              title: transformChartTextSpec(
                nextObject.chart.axes.secondaryCategory.title,
                edit,
              ),
            }
          : undefined,
        secondaryValue: nextObject.chart.axes.secondaryValue
          ? {
              ...nextObject.chart.axes.secondaryValue,
              title: transformChartTextSpec(nextObject.chart.axes.secondaryValue.title, edit),
            }
          : undefined,
      },
    };
  }

  return nextObject;
}

function transformSheetObjects(
  sheetObjects: Record<string, SheetObject> | undefined,
  edit: StructuralEdit,
  tables?: Record<string, SpreadsheetTable>,
  nextTables?: Record<string, SpreadsheetTable>,
): Record<string, SheetObject> {
  const next: Record<string, SheetObject> = {};
  for (const [key, object] of Object.entries(sheetObjects ?? {})) {
    const transformed = transformSheetObject(object, edit, tables, nextTables);
    if (!transformed) continue;
    next[key] = transformed;
  }
  return next;
}

function getAdjacentBorderCells(
  key: string,
  rows: number,
  cols: number,
): Array<{ coord: CellCoord; side: BorderSide }> {
  const edge = parseBorderEdgeKey(key);
  if (!edge) return [];

  if (edge.axis === "horizontal") {
    const result: Array<{ coord: CellCoord; side: BorderSide }> = [];
    if (edge.line > 0 && edge.line <= rows && edge.offset >= 0 && edge.offset < cols) {
      result.push({
        coord: { row: edge.line - 1, col: edge.offset },
        side: "bottom",
      });
    }
    if (edge.line >= 0 && edge.line < rows && edge.offset >= 0 && edge.offset < cols) {
      result.push({
        coord: { row: edge.line, col: edge.offset },
        side: "top",
      });
    }
    return result;
  }

  const result: Array<{ coord: CellCoord; side: BorderSide }> = [];
  if (edge.line > 0 && edge.line <= cols && edge.offset >= 0 && edge.offset < rows) {
    result.push({
      coord: { row: edge.offset, col: edge.line - 1 },
      side: "right",
    });
  }
  if (edge.line >= 0 && edge.line < cols && edge.offset >= 0 && edge.offset < rows) {
    result.push({
      coord: { row: edge.offset, col: edge.line },
      side: "left",
    });
  }
  return result;
}

function isEdgeWithinGrid(
  key: string,
  rows: number,
  cols: number,
): boolean {
  const edge = parseBorderEdgeKey(key);
  if (!edge) return false;

  if (edge.axis === "horizontal") {
    return (
      edge.line >= 0
      && edge.line <= rows
      && edge.offset >= 0
      && edge.offset < cols
    );
  }

  return (
    edge.line >= 0
    && edge.line <= cols
    && edge.offset >= 0
    && edge.offset < rows
  );
}

function transformBorderEdges(
  sheet: Worksheet,
  edit: StructuralEdit,
  rows: number,
  cols: number,
): Record<string, BorderEdge> {
  const next = new Map<string, BorderEdge>();

  for (const [key, edgeState] of Object.entries(sheet.borderEdges)) {
    const adjacentCells = getAdjacentBorderCells(key, rows, cols);
    for (const { coord, side } of adjacentCells) {
      const owner = getBorderEdgeOwnerForSide(side);
      const contribution = getBorderContributionForOwner(edgeState, owner);
      if (!contribution) continue;
      const transformed = transformCoord(coord, edit);
      if (!transformed) continue;
      const nextEdge = getCellBorderEdgeRef(transformed.row, transformed.col, side);
      const nextKey = createBorderEdgeKey(nextEdge.axis, nextEdge.line, nextEdge.offset);
      if (!isEdgeWithinGrid(nextKey, rows, cols)) continue;
      next.set(
        nextKey,
        withBorderEdgeContribution(
          next.get(nextKey),
          owner,
          contribution.style,
          contribution.order,
        ) ?? {},
      );
    }
  }

  return Object.fromEntries(next);
}

function transformSheetMerges(
  sheet: Worksheet,
  edit: StructuralEdit,
): Record<string, Worksheet["merges"][string]> {
  const next: Worksheet["merges"] = {};

  for (const region of Object.values(sheet.merges)) {
    const nextBounds = transformBounds(normalizeBounds(region), edit);
    if (
      !nextBounds
      || (
        nextBounds.topLeft.row === nextBounds.bottomRight.row
        && nextBounds.topLeft.col === nextBounds.bottomRight.col
      )
    ) continue;
    next[cellKey(nextBounds.topLeft.row, nextBounds.topLeft.col)] = {
      start: { ...nextBounds.topLeft },
      end: { ...nextBounds.bottomRight },
    };
  }

  return next;
}

function transformConditionalFormatRules(
  rules: ConditionalFormatRule[] | undefined,
  edit: StructuralEdit,
  functionRegistry?: FormulaFunctionRegistry,
): ConditionalFormatRule[] {
  const nextRules: ConditionalFormatRule[] = [];

  for (const rule of normalizeConditionalFormatRules(rules, { functionRegistry })) {
    const nextRanges = rule.ranges
      .map((range) => transformBounds(normalizeBounds(range), edit))
      .filter((bounds): bounds is RectBounds => bounds !== null)
      .map((bounds) => ({
        start: { ...bounds.topLeft },
        end: { ...bounds.bottomRight },
      }));

    if (nextRanges.length === 0) continue;
    nextRules.push({
      ...cloneConditionalFormatRule(rule),
      ranges: nextRanges,
    });
  }

  return normalizeConditionalFormatRules(nextRules, { functionRegistry });
}

function rewriteSheetDataValidationFormulas(
  sheet: Worksheet,
  options: StructuralFormulaOptions,
): void {
  if (!sheet.dataValidationRules) return;
  sheet.dataValidationRules = sheet.dataValidationRules.map((rule) => {
    const condition = rewriteDataValidationConditionFormulas(
      rule.condition,
      (formula) => rewriteFormulaForStructuralEdit(formula, options),
    );
    return condition === rule.condition ? rule : { ...rule, condition };
  });
}

function rewriteSheetConditionalFormatFormulas(
  sheet: Worksheet,
  options: StructuralFormulaOptions,
): void {
  const rules = sheet.conditionalFormats;
  if (!rules?.length) return;

  sheet.conditionalFormats = rules.map((rule) => {
    const condition = rewriteConditionalFormatConditionFormulas(
      rule.condition,
      (formula) => rewriteFormulaForStructuralEdit(formula, options),
    );
    return condition === rule.condition
      ? rule
      : {
          ...rule,
          condition,
        };
  });
}

function rewriteSheetFormulas(
  sheet: Worksheet,
  options: StructuralFormulaOptions,
  numeric: Parameters<typeof parseInput>[1],
  dateOrderPreference: Parameters<typeof parseInput>[3],
  decimalSeparator: string,
  thousandsSeparator: string,
  functionLanguage: string | undefined,
  functionRegistry?: FormulaFunctionRegistry,
): void {
  for (const cell of Object.values(sheet.cells)) {
    const nextInput = rewriteFormulaForStructuralEdit(cell.input, options);
    if (nextInput === cell.input) continue;
    cell.input = nextInput;
    parseInput(
      cell,
      numeric,
      options.locale,
      dateOrderPreference,
      decimalSeparator,
      thousandsSeparator,
      functionLanguage,
      "canonical",
      functionRegistry,
    );
  }
}

function cloneSheet(sheet: Worksheet): Worksheet {
  return {
    ...sheet,
    cells: Object.fromEntries(
      Object.entries(sheet.cells).map(([key, cell]) => [key, cloneWorkbookCell(cell)]),
    ),
    borderEdges: cloneBorderEdges(sheet.borderEdges),
    merges: Object.fromEntries(
      Object.entries(sheet.merges).map(([key, region]) => [
        key,
        {
          start: { ...region.start },
          end: { ...region.end },
        },
      ]),
    ),
    columnWidths: { ...sheet.columnWidths },
    rowHeights: { ...sheet.rowHeights },
    hiddenColumns: { ...(sheet.hiddenColumns ?? {}) },
    hiddenRows: { ...(sheet.hiddenRows ?? {}) },
    filteredRows: { ...(sheet.filteredRows ?? {}) },
    rowGroups: cloneWorksheetOutlineGroups(sheet.rowGroups),
    columnGroups: cloneWorksheetOutlineGroups(sheet.columnGroups),
    filters: cloneWorksheetFilter(sheet.filters),
    conditionalFormats: cloneConditionalFormatRules(sheet.conditionalFormats),
    dataValidationRules: transformDataValidationRanges(
      sheet.dataValidationRules,
      (bounds) => bounds,
    ),
    printSettings: cloneWorksheetPrintSettings(sheet.printSettings),
    protection: cloneWorksheetProtection(sheet.protection),
  };
}

function transformWorksheetPrintSettings(
  settings: Worksheet["printSettings"],
  edit: StructuralEdit,
): Worksheet["printSettings"] {
  const normalized = cloneWorksheetPrintSettings(settings);
  const printArea = normalized.printArea?.flatMap((range) => {
    const bounds = transformBounds(normalizeBounds(range), edit);
    return bounds
      ? [{ start: { ...bounds.topLeft }, end: { ...bounds.bottomRight } }]
      : [];
  });
  if (hasOrthogonalSpan(edit)) {
    return normalizeWorksheetPrintSettings({
      ...normalized,
      printArea: printArea && printArea.length > 0 ? printArea : undefined,
    });
  }

  return normalizeWorksheetPrintSettings({
    ...normalized,
    printArea: printArea && printArea.length > 0 ? printArea : undefined,
    manualRowBreaks: transformManualPageBreaks(normalized.manualRowBreaks, "row", edit),
    manualColumnBreaks: transformManualPageBreaks(
      normalized.manualColumnBreaks,
      "column",
      edit,
    ),
    repeatRows: transformPrintTitleRange(normalized.repeatRows, "row", edit),
    repeatColumns: transformPrintTitleRange(normalized.repeatColumns, "column", edit),
  });
}

function transformWorksheetProtection(
  protection: Worksheet["protection"],
  edit: StructuralEdit,
): Worksheet["protection"] {
  const normalized = cloneWorksheetProtection(protection);
  if (!normalized) return undefined;
  const editableRanges = normalized.editableRanges?.flatMap((editableRange) => {
    const ranges = editableRange.ranges.flatMap((range) => {
      const bounds = transformBounds(normalizeBounds(range), edit);
      return bounds
        ? [{ start: { ...bounds.topLeft }, end: { ...bounds.bottomRight } }]
        : [];
    });
    return ranges.length > 0 ? [{ ...editableRange, ranges }] : [];
  });
  return normalizeWorksheetProtection({
    ...normalized,
    editableRanges: editableRanges && editableRanges.length > 0
      ? editableRanges
      : undefined,
  });
}

function transformWorksheetOutlineGroups(
  groups: readonly WorksheetOutlineGroup[] | undefined,
  edit: StructuralEdit,
): WorksheetOutlineGroup[] {
  const transformed = (groups ?? []).flatMap((group): WorksheetOutlineGroup[] => {
    if (edit.kind === "insert") {
      if (edit.start <= group.start) {
        const start = group.start + edit.count;
        const end = Math.min(edit.limit - 1, group.end + edit.count);
        return start <= end ? [{ ...group, start, end }] : [];
      }
      if (edit.start <= group.end) {
        return [{
          ...group,
          end: Math.min(edit.limit - 1, group.end + edit.count),
        }];
      }
      return [{ ...group }];
    }

    const indices = projectRangeIndices(group.start, group.end, edit);
    return indices ? [{ ...group, ...indices }] : [];
  });
  return sortWorksheetOutlineGroups(transformed);
}

function transformPrintTitleRange(
  range: NonNullable<Worksheet["printSettings"]>["repeatRows"],
  axis: StructuralEditAxis,
  edit: StructuralEdit,
): NonNullable<Worksheet["printSettings"]>["repeatRows"] {
  if (!range || edit.axis !== axis) return range ? { ...range } : undefined;
  const projected = projectRangeIndices(range.start, range.end, edit);
  return projected
    ? { start: projected.start, end: projected.end }
    : undefined;
}

function transformManualPageBreaks(
  breaks: number[] | undefined,
  axis: StructuralEditAxis,
  edit: StructuralEdit,
): number[] | undefined {
  if (!breaks || edit.axis !== axis) return breaks ? [...breaks] : undefined;

  const deletionEnd = edit.start + edit.count - 1;
  const transformed = breaks.flatMap((index): number[] => {
    if (edit.kind === "insert") {
      if (index < edit.start) return [index];
      const nextIndex = index + edit.count;
      return nextIndex < edit.limit ? [nextIndex] : [];
    }
    if (index < edit.start) return [index];
    if (index <= deletionEnd) {
      return edit.start > 0 && edit.start < edit.limit ? [edit.start] : [];
    }
    return [index - edit.count];
  });
  const unique = [...new Set(transformed.filter((index) => (
    index > 0 && index < edit.limit
  )))].sort((left, right) => left - right);
  return unique.length > 0 ? unique : undefined;
}

function transformWorksheetFilter(
  filter: WorksheetFilter | undefined,
  edit: StructuralEdit,
): WorksheetFilter | undefined {
  if (!filter) return undefined;

  const currentBounds = normalizeBounds(filter.range);
  if (!isBoundsAffectedByStructuralEdit(currentBounds, edit)) {
    return cloneWorksheetFilter(filter);
  }

  const nextBounds = transformBounds(currentBounds, edit);
  if (!nextBounds) return undefined;

  const nextCriteria: Record<number, WorksheetFilterCriterion> = {};
  for (const [key, criterion] of Object.entries(filter.criteria)) {
    const col = Number.parseInt(key, 10);
    const nextCol = edit.axis === "column"
      ? transformCellIndex(col, edit)
      : col;
    if (nextCol === null) continue;
    nextCriteria[nextCol] = cloneFilterCriterion(criterion);
  }

  const nextSort = transformWorksheetFilterSort(filter.sort, edit);

  return {
    range: {
      start: { ...nextBounds.topLeft },
      end: { ...nextBounds.bottomRight },
    },
    criteria: nextCriteria,
    ...(nextSort ? { sort: nextSort } : {}),
  };
}

function transformWorksheetFilterSort(
  sort: WorksheetFilterSort | undefined,
  edit: StructuralEdit,
): WorksheetFilterSort | undefined {
  if (!sort) return undefined;
  if (edit.axis !== "column") {
    return { ...sort };
  }

  const nextCol = transformCellIndex(sort.col, edit);
  if (nextCol === null) return undefined;

  return { ...sort, col: nextCol };
}

export function applyStructuralEditToSheet(
  sheet: Worksheet,
  edit: StructuralEdit,
  rows: number,
  cols: number,
  functionRegistry?: FormulaFunctionRegistry,
): Worksheet {
  const isCellShift = hasOrthogonalSpan(edit);
  const filters = transformWorksheetFilter(sheet.filters, edit);
  const filteredRows = sheet.filters && !filters
    ? {}
    : edit.axis === "row" && (!isCellShift || (
        sheet.filters
        && isBoundsAffectedByStructuralEdit(normalizeBounds(sheet.filters.range), edit)
      ))
      ? transformIndexedMap(sheet.filteredRows, edit)
      : { ...(sheet.filteredRows ?? {}) };

  return {
    ...sheet,
    cells: transformSheetCells(sheet, edit),
    borderEdges: transformBorderEdges(sheet, edit, rows, cols),
    merges: transformSheetMerges(sheet, edit),
    columnWidths:
      edit.axis === "column" && !isCellShift
        ? transformIndexedMap(sheet.columnWidths, edit)
        : { ...sheet.columnWidths },
    rowHeights:
      edit.axis === "row" && !isCellShift
        ? transformIndexedMap(sheet.rowHeights, edit)
        : { ...sheet.rowHeights },
    hiddenColumns:
      edit.axis === "column" && !isCellShift
        ? transformIndexedMap(sheet.hiddenColumns, edit)
        : { ...(sheet.hiddenColumns ?? {}) },
    hiddenRows:
      edit.axis === "row" && !isCellShift
        ? transformIndexedMap(sheet.hiddenRows, edit)
        : { ...(sheet.hiddenRows ?? {}) },
    rowGroups:
      edit.axis === "row" && !isCellShift
        ? transformWorksheetOutlineGroups(sheet.rowGroups, edit)
        : cloneWorksheetOutlineGroups(sheet.rowGroups),
    columnGroups:
      edit.axis === "column" && !isCellShift
        ? transformWorksheetOutlineGroups(sheet.columnGroups, edit)
        : cloneWorksheetOutlineGroups(sheet.columnGroups),
    filteredRows,
    filters,
    conditionalFormats: transformConditionalFormatRules(
      sheet.conditionalFormats,
      edit,
      functionRegistry,
    ),
    dataValidationRules: transformDataValidationRanges(
      sheet.dataValidationRules,
      (bounds) => transformBounds(bounds, edit),
    ),
    printSettings: transformWorksheetPrintSettings(sheet.printSettings, edit),
    protection: transformWorksheetProtection(sheet.protection, edit),
  };
}

export function applyStructuralEditToWorkbook(
  sheets: Record<string, Worksheet>,
  namedRanges: Record<string, NamedRange>,
  edit: StructuralEdit,
  options: {
    rows: number;
    cols: number;
    locale?: string;
    numeric: Parameters<typeof parseInput>[1];
    dateOrderPreference: Parameters<typeof parseInput>[3];
    decimalSeparator: string;
    thousandsSeparator: string;
    functionLanguage?: string;
    functionRegistry?: FormulaFunctionRegistry;
    sheetObjects?: Record<string, SheetObject>;
    tables?: Record<string, SpreadsheetTable>;
    nextTables?: Record<string, SpreadsheetTable>;
  },
): {
  sheets: Record<string, Worksheet>;
  namedRanges: Record<string, NamedRange>;
  sheetObjects: Record<string, SheetObject>;
} {
  const nextSheets: Record<string, Worksheet> = {};
  for (const [sheetId, sheet] of Object.entries(sheets)) {
    if (sheetId === edit.targetSheetId) {
      nextSheets[sheetId] = applyStructuralEditToSheet(
          sheet,
          edit,
          options.rows,
          options.cols,
          options.functionRegistry,
        );
      continue;
    }
    const cloned = cloneSheet(sheet);
    // The owner index addresses CF rules by canonical normalized ordinal.
    // Canonicalize every projected sheet so a cross-sheet patch applies to
    // the same ordinal even when hostile stored priorities are out of order.
    cloned.conditionalFormats = normalizeConditionalFormatRules(
      cloned.conditionalFormats,
      { functionRegistry: options.functionRegistry },
    );
    nextSheets[sheetId] = cloned;
  }

  // Source ranges are workbook references, so an edit on one sheet must
  // update rules owned by every sheet that points at that source sheet.
  for (const sheet of Object.values(nextSheets)) {
    sheet.dataValidationRules = transformDataValidationSourceRanges(
      sheet.dataValidationRules,
      (source) => source.sheetId === edit.targetSheetId
        ? transformBounds(normalizeBounds(source.range), edit)
        : normalizeBounds(source.range),
    );
    for (const cell of Object.values(sheet.cells)) {
      const hyperlink = cell.hyperlink;
      if (hyperlink?.kind !== "range" || hyperlink.sheetId !== edit.targetSheetId) {
        continue;
      }
      const transformed = transformBounds(normalizeBounds(hyperlink.range), edit);
      if (!transformed) {
        delete cell.hyperlink;
        continue;
      }
      cell.hyperlink = {
        ...hyperlink,
        range: {
          start: { ...transformed.topLeft },
          end: { ...transformed.bottomRight },
        },
      };
    }
  }

  const nextNamedRanges: Record<string, NamedRange> = {};
  for (const [key, namedRange] of Object.entries(namedRanges)) {
    const transformed = transformNamedRange(namedRange, edit);
    if (transformed.refersTo) {
      const hostSheetName = nextSheets[transformed.sheetId]?.name
        ?? sheets[transformed.sheetId]?.name
        ?? edit.targetSheetName;
      transformed.refersTo = rewriteFormulaForStructuralEdit(
        transformed.refersTo,
        {
          hostSheetName,
          targetSheetName: edit.targetSheetName,
          axis: edit.axis,
          kind: edit.kind,
          start: edit.start,
          count: edit.count,
          limit: edit.limit,
          ...(edit.orthogonalStart !== undefined
            ? { orthogonalStart: edit.orthogonalStart }
            : {}),
          ...(edit.orthogonalEnd !== undefined
            ? { orthogonalEnd: edit.orthogonalEnd }
            : {}),
          locale: options.locale,
          decimalSeparator: options.decimalSeparator,
        },
      );
    }
    nextNamedRanges[key] = transformed;
  }

  for (const sheet of Object.values(nextSheets)) {
    const structuralFormulaOptions: StructuralFormulaOptions = {
      hostSheetName: sheet.name,
      targetSheetName: edit.targetSheetName,
      axis: edit.axis,
      kind: edit.kind,
      start: edit.start,
      count: edit.count,
      limit: edit.limit,
      ...(edit.orthogonalStart !== undefined
        ? { orthogonalStart: edit.orthogonalStart }
        : {}),
      ...(edit.orthogonalEnd !== undefined
        ? { orthogonalEnd: edit.orthogonalEnd }
        : {}),
      locale: options.locale,
      decimalSeparator: options.decimalSeparator,
    };

    rewriteSheetFormulas(
      sheet,
      structuralFormulaOptions,
      options.numeric,
      options.dateOrderPreference,
      options.decimalSeparator,
      options.thousandsSeparator,
      options.functionLanguage,
      options.functionRegistry,
    );
    rewriteSheetConditionalFormatFormulas(sheet, structuralFormulaOptions);
    rewriteSheetDataValidationFormulas(sheet, structuralFormulaOptions);
  }

  return {
    sheets: nextSheets,
    namedRanges: nextNamedRanges,
    sheetObjects: options.sheetObjects
      ? transformSheetObjects(
          options.sheetObjects,
          edit,
          options.tables,
          options.nextTables,
        )
      : {},
  };
}
