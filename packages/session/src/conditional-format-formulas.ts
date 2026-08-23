import {
  resolveNamedRange,
  resolveQualifiedNamedRange,
} from "@msheet/core/named-ranges";
import type {
  CellCoord,
  CellRange,
  NamedRange,
  SelectionRange,
  Worksheet,
} from "@msheet/core/types";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula/function-registry";
import {
  buildFormulaRangeReferenceLabel,
  buildFormulaReferenceLabel,
  canonicalizeFormulaInput,
  extractFormulaRefs,
  getFormulaExpression,
  localizeFormulaInput,
  normalizeFormulaReferenceSelection,
  startFormulaReferenceEdit,
  type FormulaRef,
  type FormulaReferenceEditState,
} from "@msheet/formula-language";
import { normalizeConditionalFormatFormulaInput } from "@msheet/conditional-formatting";
import type { WorkbookReadView } from "@msheet/workbook";
import { cellsForCellRange, formatCellRange } from "./conditional-format-ranges";

type FormulaDialectOptions = Parameters<typeof canonicalizeFormulaInput>[1];

export interface ConditionalFormulaReferenceEditInput {
  value: string;
  label: string;
  selectionStart: number;
  selectionEnd: number;
  target: CellCoord;
  current: CellCoord;
  sheetId: string;
  activeState?: FormulaReferenceEditState | null;
  replaceNonFormulaValue?: boolean;
}

export interface ConditionalFormulaReferenceEditOutput {
  value: string;
  cursor: number;
  referenceState: FormulaReferenceEditState;
}

export interface FormulaDocumentContext {
  sheets: WorkbookReadView<Record<string, Worksheet>>;
  namedRanges: WorkbookReadView<Record<string, NamedRange>>;
  workbookName?: string;
}

export function formatConditionalFormulaReferenceRanges(
  ranges: readonly Pick<CellRange, "start" | "end">[],
  refSheetId: string,
  separator: string,
  editingSheetId: string | null,
  document: FormulaDocumentContext,
): string {
  const context = {
    // Formula-language label builders are pure and predate Workbook read views.
    sheets: document.sheets as Record<string, Worksheet>,
    namedRanges: document.namedRanges as Record<string, NamedRange>,
    editingSheetId,
  };

  return ranges.map((range) => (
    range.start.row === range.end.row && range.start.col === range.end.col
      ? buildFormulaReferenceLabel(range.start, refSheetId, context)
      : buildFormulaRangeReferenceLabel(range.start, range.end, refSheetId, context)
  )).join(`${separator} `);
}

export function getConditionalFormatRangeHighlightRefs(
  ranges: SelectionRange[] | null,
  refColors: readonly string[],
): FormulaRef[] {
  if (!ranges) return [];

  return ranges.map((range, index) => ({
    start: 0,
    end: 0,
    label: formatCellRange(range),
    color: refColors[index % refColors.length],
    cells: cellsForCellRange(range),
  }));
}

export function getConditionalFormulaHighlightRefs(
  input: string,
  options: {
    document: FormulaDocumentContext;
    locale?: string;
    decimalSeparator?: string;
    worksheetId?: string | null;
  },
): FormulaRef[] {
  const expression = getFormulaExpression(input);
  if (expression === null) return [];

  return extractFormulaRefs(expression, {
    locale: options.locale,
    decimalSeparator: options.decimalSeparator,
    resolveDefinedName(name, qualifier) {
      const namedRange = qualifier
        ? resolveQualifiedNamedRange(
            options.document.namedRanges,
            name,
            qualifier,
            options.document.sheets as Record<string, Worksheet>,
            options.document.workbookName,
          )
        : resolveNamedRange(
            options.document.namedRanges,
            name,
            options.worksheetId,
          );
      if (!namedRange || namedRange.referenceError || namedRange.refersTo) return undefined;

      const sheet = options.document.sheets[namedRange.sheetId];
      if (!sheet) return undefined;

      return {
        cells: cellsForCellRange(namedRange),
        sheet: sheet.name,
      };
    },
  });
}

export function normalizeConditionalFormulaInputForUi(
  value: string,
  options: {
    dialectOptions: FormulaDialectOptions;
    functionRegistry?: FormulaFunctionRegistryReadView;
  },
): string | null {
  const formula = value.trim();
  if (["", "=", "+"].includes(formula)) return null;

  const canonical = canonicalizeFormulaInput(
    formula.startsWith("=") || formula.startsWith("+") ? formula : `=${formula}`,
    options.dialectOptions,
  );
  return normalizeConditionalFormatFormulaInput(canonical, {
    functionRegistry: options.functionRegistry,
  });
}

export function localizeConditionalFormulaForUi(
  formula: string,
  dialectOptions: FormulaDialectOptions,
): string {
  return localizeFormulaInput(formula, dialectOptions);
}

export function startConditionalFormulaReferenceEdit(
  input: ConditionalFormulaReferenceEditInput,
): ConditionalFormulaReferenceEditOutput {
  const selection = normalizeFormulaReferenceSelection(input.value, {
    start: input.selectionStart,
    end: input.selectionEnd,
  });
  const edit = startFormulaReferenceEdit({
    value: input.value,
    label: input.label,
    selectionStart: selection.start,
    selectionEnd: selection.end,
    target: input.target,
    current: input.current,
    sheetId: input.sheetId,
    activeState: input.activeState,
    ensureFormulaPrefix: true,
    replaceNonFormulaValue: input.replaceNonFormulaValue,
  });

  return {
    value: edit.value,
    cursor: edit.cursor,
    referenceState: edit.referenceState,
  };
}
