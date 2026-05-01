import { coordToLabel } from "@msheet/core/cell-address";
import type { CellCoord, NamedRange } from "@msheet/core/types";
import { findNamedRangeForBounds } from "@msheet/core/named-ranges";
import { getFormulaInputParts } from "../formula/input";
import { serializeSheetName } from "../formula/sheet-names";

export interface FormulaReferenceSpan {
  start: number;
  end: number;
}

export interface FormulaReferenceSelection {
  start: number;
  end: number;
}

export interface FormulaReferenceEditState {
  anchor: CellCoord | null;
  current: CellCoord | null;
  sheetId: string | null;
  refStart: number;
  refLength: number;
}

export interface FormulaReferenceEditResult {
  value: string;
  cursor: number;
  refStart: number;
  refLength: number;
}

export interface FormulaReferenceStateEditResult extends FormulaReferenceEditResult {
  referenceState: FormulaReferenceEditState;
}

export interface FormulaReferenceLabelContext {
  sheets: Record<string, { name: string }>;
  namedRanges?: Record<string, NamedRange>;
  editingSheetId?: string | null;
}

interface InsertFormulaReferenceOptions {
  value: string;
  label: string;
  selectionStart: number;
  selectionEnd?: number;
  activeReference?: FormulaReferenceSpan | null;
  ensureFormulaPrefix?: boolean;
  replaceNonFormulaValue?: boolean;
}

interface StartFormulaReferenceEditOptions extends Omit<InsertFormulaReferenceOptions, "activeReference"> {
  target: CellCoord;
  current?: CellCoord;
  sheetId: string;
  activeState?: FormulaReferenceEditState | null;
}

interface ReplaceFormulaReferenceEditOptions {
  value: string;
  label: string;
  state: FormulaReferenceEditState;
  current?: CellCoord;
}

export function isFormulaReferenceInput(value: string): boolean {
  const trimmed = value.trim();
  return trimmed.startsWith("=") || trimmed.startsWith("+");
}

export function createInactiveFormulaReferenceEditState(): FormulaReferenceEditState {
  return {
    anchor: null,
    current: null,
    sheetId: null,
    refStart: 0,
    refLength: 0,
  };
}

export function getFormulaReferenceEditSpan(
  state: FormulaReferenceEditState | null | undefined,
): FormulaReferenceSpan | null {
  if (!state?.anchor) return null;
  return {
    start: state.refStart,
    end: state.refStart + state.refLength,
  };
}

export function normalizeFormulaReferenceSelection(
  value: string,
  selection: FormulaReferenceSelection,
): FormulaReferenceSelection {
  const parts = getFormulaInputParts(value);
  if (!parts) return selection;

  const expressionStart = parts.prefixIndex + 1;
  return {
    start: Math.max(selection.start, expressionStart),
    end: Math.max(selection.end, expressionStart),
  };
}

export function buildFormulaReferenceLabel(
  coord: CellCoord,
  refSheetId: string,
  context: FormulaReferenceLabelContext,
): string {
  const namedRange = findNamedRangeForBounds(
    context.namedRanges ?? {},
    refSheetId,
    coord,
  );
  if (namedRange) return namedRange.name;

  const label = coordToLabel(coord);
  if (context.editingSheetId && refSheetId !== context.editingSheetId) {
    const sheet = context.sheets[refSheetId];
    return sheet ? `${serializeSheetName(sheet.name)}!${label}` : label;
  }

  return label;
}

export function buildFormulaRangeReferenceLabel(
  anchor: CellCoord,
  end: CellCoord,
  refSheetId: string,
  context: FormulaReferenceLabelContext,
): string {
  const namedRange = findNamedRangeForBounds(
    context.namedRanges ?? {},
    refSheetId,
    anchor,
    end,
  );
  if (namedRange) return namedRange.name;

  const sheet = context.sheets[refSheetId];
  const prefix =
    context.editingSheetId && refSheetId !== context.editingSheetId && sheet
      ? `${serializeSheetName(sheet.name)}!`
      : "";
  return `${prefix}${coordToLabel(anchor)}:${coordToLabel(end)}`;
}

function clamp(value: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, value));
}

function replaceReferenceAtSpan(
  value: string,
  label: string,
  start: number,
  end: number,
): FormulaReferenceEditResult {
  const refStart = clamp(start, 0, value.length);
  const refEnd = clamp(end, refStart, value.length);
  const nextValue = `${value.slice(0, refStart)}${label}${value.slice(refEnd)}`;
  const cursor = refStart + label.length;

  return {
    value: nextValue,
    cursor,
    refStart,
    refLength: label.length,
  };
}

export function insertFormulaReference(
  options: InsertFormulaReferenceOptions,
): FormulaReferenceEditResult {
  if (options.activeReference) {
    return replaceReferenceAtSpan(
      options.value,
      options.label,
      options.activeReference.start,
      options.activeReference.end,
    );
  }

  let value = options.value;
  let selectionStart = clamp(options.selectionStart, 0, value.length);
  let selectionEnd = clamp(options.selectionEnd ?? selectionStart, selectionStart, value.length);

  if (options.ensureFormulaPrefix && !getFormulaInputParts(value)) {
    if (options.replaceNonFormulaValue) {
      value = "=";
      selectionStart = 1;
      selectionEnd = 1;
    } else {
      value = `=${value}`;
      selectionStart += 1;
      selectionEnd += 1;
    }
  }

  let refStart = selectionStart;
  if (selectionStart === selectionEnd) {
    const before = value.slice(0, selectionStart);
    const partialMatch = before.match(/[\w$]*$/);
    const partialLength = partialMatch ? partialMatch[0].length : 0;
    refStart = selectionStart - partialLength;
  }

  return replaceReferenceAtSpan(value, options.label, refStart, selectionEnd);
}

export function replaceFormulaReference(
  value: string,
  label: string,
  activeReference: FormulaReferenceSpan,
): FormulaReferenceEditResult {
  return replaceReferenceAtSpan(value, label, activeReference.start, activeReference.end);
}

export function startFormulaReferenceEdit(
  options: StartFormulaReferenceEditOptions,
): FormulaReferenceStateEditResult {
  const edit = insertFormulaReference({
    value: options.value,
    label: options.label,
    selectionStart: options.selectionStart,
    selectionEnd: options.selectionEnd,
    activeReference: getFormulaReferenceEditSpan(options.activeState),
    ensureFormulaPrefix: options.ensureFormulaPrefix,
    replaceNonFormulaValue: options.replaceNonFormulaValue,
  });

  return {
    ...edit,
    referenceState: {
      anchor: { ...options.target },
      current: options.current ? { ...options.current } : { ...options.target },
      sheetId: options.sheetId,
      refStart: edit.refStart,
      refLength: edit.refLength,
    },
  };
}

export function replaceFormulaReferenceEdit(
  options: ReplaceFormulaReferenceEditOptions,
): FormulaReferenceStateEditResult | null {
  const span = getFormulaReferenceEditSpan(options.state);
  if (!span) return null;

  const edit = replaceFormulaReference(options.value, options.label, span);
  return {
    ...edit,
    referenceState: {
      ...options.state,
      current: options.current ? { ...options.current } : options.state.current,
      refStart: edit.refStart,
      refLength: edit.refLength,
    },
  };
}
