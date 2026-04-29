import { useRef } from "react";
import { engine, useSpreadsheetStore } from "./spreadsheet-store";
import type { CellCoord, CellData, CellFormat } from "@msheet/engine/core/types";
import { cloneCellFormat } from "@msheet/engine/cell-format";
import { getEffectiveCellData } from "@msheet/engine/conditional-formatting";
import { buildConditionalFormatEvaluationOptions } from "./conditional-format-evaluation";
import {
  getFormulaAutocomplete,
  type FormulaAutocompleteResult,
} from "@msheet/engine/formula/autocomplete";
import { getFormulaExpression } from "@msheet/engine/formula/input";
import {
  getFormulaSignatureHelp,
  resolveFormulaSignatureOptionIndex,
  type FormulaSignatureHelpResult,
} from "@msheet/engine/formula/signature-help";
import { extractFormulaRefs, FormulaRef } from "@msheet/engine/formula/ref-highlight";
import { normalizeNamedRangeKey } from "@msheet/engine/named-ranges";
import { isNumericValue, numericEquals } from "@msheet/engine/numeric";
import {
  getSelectionEdgeMask,
  isBoundsInSelection,
  SELECTION_EDGE_BOTTOM,
  SELECTION_EDGE_LEFT,
  SELECTION_EDGE_RIGHT,
  SELECTION_EDGE_TOP,
  SELECTION_IN_RANGE,
} from "@msheet/engine/layout";
import { getMergeBounds, getMergeInfo, normalizeBounds } from "@msheet/engine/merge-model";

export interface CellMergeState {
  anchor: CellCoord;
  isAnchor: boolean;
  isCovered: boolean;
  rowSpan: number;
  colSpan: number;
}

function areFormatsEqual(a?: CellFormat, b?: CellFormat): boolean {
  return (
    a?.bold === b?.bold &&
    a?.italic === b?.italic &&
    a?.underline === b?.underline &&
    a?.strikethrough === b?.strikethrough &&
    a?.fontFamily === b?.fontFamily &&
    a?.fontSize === b?.fontSize &&
    a?.textColor === b?.textColor &&
    a?.bgColor === b?.bgColor &&
    a?.align === b?.align &&
    a?.verticalAlign === b?.verticalAlign &&
    a?.wrapStyle === b?.wrapStyle &&
    a?.displayFormat === b?.displayFormat &&
    a?.displayFormatSource === b?.displayFormatSource &&
    a?.dataBar?.color === b?.dataBar?.color &&
    a?.dataBar?.ratio === b?.dataBar?.ratio &&
    a?.dataBar?.axisRatio === b?.dataBar?.axisRatio &&
    a?.dataBar?.axisColor === b?.dataBar?.axisColor &&
    a?.dataBar?.direction === b?.dataBar?.direction &&
    a?.dataBar?.showValue === b?.dataBar?.showValue
  );
}

function cloneCellData(cell: CellData | undefined): CellData | undefined {
  if (!cell) return undefined;
  return {
    ...cell,
    format: cloneCellFormat(cell.format),
    spill: cell.spill?.kind === "child"
      ? {
          kind: "child",
          anchor: { ...cell.spill.anchor },
        }
      : cell.spill?.kind === "anchor"
        ? {
            kind: "anchor",
            width: cell.spill.width,
            height: cell.spill.height,
          }
        : undefined,
  };
}

function areCellValuesEqual(a: CellData["value"], b: CellData["value"]): boolean {
  if (a === b) return true;
  if (isNumericValue(a) && isNumericValue(b)) return numericEquals(a, b);
  return false;
}

export function useCellData(row: number, col: number): CellData | undefined {
  const prevRef = useRef<CellData | undefined>(undefined);
  return useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    const anchor = getMergeInfo(sheet, { row, col })?.anchor ?? { row, col };
    const cell = getEffectiveCellData(sheet, anchor, buildConditionalFormatEvaluationOptions(s));
    const prev = prevRef.current;

    if (
      prev &&
      cell &&
      prev.input === cell.input &&
      areCellValuesEqual(prev.value, cell.value) &&
      areFormatsEqual(prev.format, cell.format)
    ) {
      return prev;
    }

    if (!prev && !cell) return prev;

    const next = cloneCellData(cell);
    prevRef.current = next;
    return next;
  });
}

export function useCellMergeState(row: number, col: number): CellMergeState {
  const prevRef = useRef<CellMergeState | null>(null);
  return useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    const info = getMergeInfo(sheet, { row, col });
    const next = !info
      ? {
          anchor: { row, col },
          isAnchor: true,
          isCovered: false,
          rowSpan: 1,
          colSpan: 1,
        }
      : {
          anchor: info.anchor,
          isAnchor: info.isAnchor,
          isCovered: !info.isAnchor,
          rowSpan: normalizeBounds(info.region).bottomRight.row - normalizeBounds(info.region).topLeft.row + 1,
          colSpan: normalizeBounds(info.region).bottomRight.col - normalizeBounds(info.region).topLeft.col + 1,
        };

    const prev = prevRef.current;
    if (
      prev &&
      prev.anchor.row === next.anchor.row &&
      prev.anchor.col === next.anchor.col &&
      prev.isAnchor === next.isAnchor &&
      prev.isCovered === next.isCovered &&
      prev.rowSpan === next.rowSpan &&
      prev.colSpan === next.colSpan
    ) {
      return prev;
    }

    prevRef.current = next;
    return next;
  });
}

export function useIsActiveCell(row: number, col: number): boolean {
  return useSpreadsheetStore(
    (s) => s.selection.activeCell.row === row && s.selection.activeCell.col === col,
  );
}

export function useIsSelected(row: number, col: number): boolean {
  return useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    const bounds = getMergeBounds(sheet, { row, col });
    return isBoundsInSelection(bounds, s.selection);
  });
}

export function useActiveSheetId(): string {
  return useSpreadsheetStore((s) => s.activeSheetId);
}

export function useSheetNames(): { id: string; name: string }[] {
  const prevRef = useRef<{ id: string; name: string }[]>([]);
  return useSpreadsheetStore((s) => {
    const next = s.sheetOrder.map((id) => ({ id, name: s.sheets[id].name }));
    const prev = prevRef.current;
    // Shallow compare arrays of {id, name}
    if (
      prev.length === next.length &&
      prev.every((p, i) => p.id === next[i].id && p.name === next[i].name)
    ) {
      return prev;
    }
    prevRef.current = next;
    return next;
  });
}

export function useColumnWidth(col: number): number {
  return useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    return sheet?.columnWidths[col] ?? 100;
  });
}

export function useRowHeight(row: number): number {
  return useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    return sheet?.rowHeights[row] ?? 24;
  });
}

export function useEditingCell() {
  return useSpreadsheetStore((s) => s.editingCell);
}

export function useEditValue() {
  return useSpreadsheetStore((s) => s.editValue);
}

/** Returns formula refs when editing a formula, memoized by editValue */
export function useFormulaRefs(): FormulaRef[] {
  const editValue = useSpreadsheetStore((s) => s.editValue);
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  const locale = useSpreadsheetStore((s) => s.locale);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const namedRanges = useSpreadsheetStore((s) => s.namedRanges);
  const sheets = useSpreadsheetStore((s) => s.sheets);
  const sheetNames = useSheetNames();
  const prevRef = useRef<{ key: string; refs: FormulaRef[] }>({ key: "", refs: [] });
  const formula = getFormulaExpression(editValue);

  if (!editingCell || formula === null) {
    if (prevRef.current.refs.length > 0) {
      prevRef.current = { key: "", refs: [] };
    }
    return prevRef.current.refs;
  }

  const namedRangesKey = Object.entries(namedRanges)
    .sort(([left], [right]) => left.localeCompare(right))
    .map(([key, namedRange]) =>
      `${key}:${namedRange.sheetId}:${namedRange.start.row},${namedRange.start.col}:${namedRange.end.row},${namedRange.end.col}`,
    )
    .join("\u0001");
  const sheetNamesKey = sheetNames
    .map(({ id, name }) => `${id}:${name}`)
    .join("\u0001");
  const key = `${locale}\u0000${decimalSeparator}\u0000${sheetNamesKey}\u0000${namedRangesKey}\u0000${formula}`;
  if (key === prevRef.current.key) return prevRef.current.refs;
  const refs = extractFormulaRefs(formula, {
    locale,
    decimalSeparator,
    resolveDefinedName(name) {
      const namedRange = namedRanges[normalizeNamedRangeKey(name)];
      if (!namedRange) return undefined;

      const sheet = sheets[namedRange.sheetId];
      if (!sheet) return undefined;

      const cells: CellCoord[] = [];
      for (let row = namedRange.start.row; row <= namedRange.end.row; row += 1) {
        for (let col = namedRange.start.col; col <= namedRange.end.col; col += 1) {
          cells.push({ row, col });
        }
      }

      return {
        cells,
        sheet: sheet.name,
      };
    },
  });
  prevRef.current = { key, refs };
  return refs;
}

export function useFormulaAutocomplete():
  { result: FormulaAutocompleteResult | null; activeIndex: number } {
  const editValue = useSpreadsheetStore((s) => s.editValue);
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  const formulaRefAnchor = useSpreadsheetStore((s) => s.formulaRefAnchor);
  const editorSelectionStart = useSpreadsheetStore((s) => s.editorSelectionStart);
  const editorSelectionEnd = useSpreadsheetStore((s) => s.editorSelectionEnd);
  const locale = useSpreadsheetStore((s) => s.locale);
  const functionLanguage = useSpreadsheetStore((s) => s.functionLanguage);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const namedRanges = useSpreadsheetStore((s) => s.namedRanges);
  const sheets = useSpreadsheetStore((s) => s.sheets);
  const formulaAutocompleteIndex = useSpreadsheetStore((s) => s.formulaAutocompleteIndex);
  const prevRef = useRef<{ key: string; result: FormulaAutocompleteResult | null }>({
    key: "",
    result: null,
  });

  if (!editingCell || formulaRefAnchor || editorSelectionStart !== editorSelectionEnd) {
    if (prevRef.current.result !== null) {
      prevRef.current = { key: "", result: null };
    }
    return { result: null, activeIndex: 0 };
  }

  const namedRangesKey = Object.entries(namedRanges)
    .sort(([left], [right]) => left.localeCompare(right))
    .map(([key, namedRange]) =>
      `${key}:${namedRange.sheetId}:${namedRange.start.row},${namedRange.start.col}:${namedRange.end.row},${namedRange.end.col}`,
    )
    .join("\u0001");
  const sheetNamesKey = Object.entries(sheets)
    .sort(([left], [right]) => left.localeCompare(right))
    .map(([sheetId, sheet]) => `${sheetId}:${sheet.name}`)
    .join("\u0001");
  const key = `${locale}\u0000${functionLanguage}\u0000${decimalSeparator}\u0000${editorSelectionEnd}\u0000${sheetNamesKey}\u0000${namedRangesKey}\u0000${editValue}`;
  if (key !== prevRef.current.key) {
    prevRef.current = {
      key,
      result: getFormulaAutocomplete(editValue, editorSelectionEnd, {
        locale,
        functionLanguage,
        decimalSeparator,
        namedRanges,
        functionRegistry: engine.getFormulaFunctionRegistry(),
        sheetNames: Object.fromEntries(
          Object.entries(sheets).map(([sheetId, sheet]) => [sheetId, sheet.name]),
        ),
      }),
    };
  }

  const result = prevRef.current.result;
  if (!result || formulaAutocompleteIndex < 0) {
    return { result: null, activeIndex: 0 };
  }

  return {
    result,
    activeIndex: Math.min(formulaAutocompleteIndex, result.suggestions.length - 1),
  };
}

export function useFormulaSignatureHelp(): FormulaSignatureHelpResult | null {
  const editValue = useSpreadsheetStore((s) => s.editValue);
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  const editorSelectionStart = useSpreadsheetStore((s) => s.editorSelectionStart);
  const editorSelectionEnd = useSpreadsheetStore((s) => s.editorSelectionEnd);
  const locale = useSpreadsheetStore((s) => s.locale);
  const functionLanguage = useSpreadsheetStore((s) => s.functionLanguage);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const prevRef = useRef<{ key: string; result: FormulaSignatureHelpResult | null }>({
    key: "",
    result: null,
  });

  if (!editingCell || editorSelectionStart !== editorSelectionEnd) {
    if (prevRef.current.result !== null) {
      prevRef.current = { key: "", result: null };
    }
    return null;
  }

  const key = `${locale}\u0000${functionLanguage}\u0000${decimalSeparator}\u0000${editorSelectionEnd}\u0000${editValue}`;
  if (key !== prevRef.current.key) {
    prevRef.current = {
      key,
      result: getFormulaSignatureHelp(editValue, editorSelectionEnd, {
        locale,
        functionLanguage,
        decimalSeparator,
        functionRegistry: engine.getFormulaFunctionRegistry(),
      }),
    };
  }

  return prevRef.current.result;
}

export function useFormulaSignatureOptionIndex(
  help: FormulaSignatureHelpResult | null,
): number {
  const editValue = useSpreadsheetStore((s) => s.editValue);
  const rawIndex = useSpreadsheetStore((s) => s.formulaSignatureOptionIndex);

  if (!help) return -1;
  return resolveFormulaSignatureOptionIndex(editValue, help, rawIndex) ?? -1;
}

// Encodes edge info as a bitmask: top=1, bottom=2, left=4, right=8, in_range=16
export const EDGE_TOP = SELECTION_EDGE_TOP;
export const EDGE_BOTTOM = SELECTION_EDGE_BOTTOM;
export const EDGE_LEFT = SELECTION_EDGE_LEFT;
export const EDGE_RIGHT = SELECTION_EDGE_RIGHT;
export const IN_RANGE = SELECTION_IN_RANGE;

export function useSelectionEdge(row: number, col: number): number {
  return useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    const merge = getMergeInfo(sheet, { row, col });
    if (merge && !merge.isAnchor) return 0;

    const bounds = getMergeBounds(sheet, { row, col });
    return getSelectionEdgeMask(bounds, s.selection);
  });
}
