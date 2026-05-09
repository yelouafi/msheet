import { useRef } from "react";
import { session } from "./spreadsheet-runtime";
import { useSpreadsheetStore } from "./spreadsheet-store";
import type {
  FormulaAutocompleteResult,
  FormulaRef,
  FormulaRefTextSegment,
  FormulaSignatureHelpResult,
} from "@msheet/session";

export function useFormulaArgumentSeparator(): string {
  return useSpreadsheetStore(() => session.getFormulaArgumentSeparator());
}

export function useFormulaRefs(): FormulaRef[] {
  const editValue = useSpreadsheetStore((s) => s.editValue);
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  const locale = useSpreadsheetStore((s) => s.locale);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const namedRanges = useSpreadsheetStore((s) => s.namedRanges);
  const sheetNamesKey = useSpreadsheetStore((s) =>
    s.sheetOrder
      .map((sheetId) => `${sheetId}:${s.sheets[sheetId]?.name ?? ""}`)
      .join("\u0001"),
  );
  const prevRef = useRef<{ key: string; refs: FormulaRef[] }>({ key: "", refs: [] });

  if (!editingCell) {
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
  const key = `${locale}\u0000${decimalSeparator}\u0000${sheetNamesKey}\u0000${namedRangesKey}\u0000${editValue}`;
  if (key === prevRef.current.key) return prevRef.current.refs;

  const refs = session.getFormulaRefs();
  prevRef.current = { key, refs };
  return refs;
}

export function useFormulaRefTextSegments(): FormulaRefTextSegment[] {
  const editValue = useSpreadsheetStore((s) => s.editValue);
  const refs = useFormulaRefs();
  const prevRef = useRef<{ key: string; segments: FormulaRefTextSegment[] }>({
    key: "",
    segments: [],
  });

  if (refs.length === 0) {
    if (prevRef.current.segments.length > 0) {
      prevRef.current = { key: "", segments: [] };
    }
    return prevRef.current.segments;
  }

  const refsKey = refs
    .map((ref) => `${ref.start}:${ref.end}:${ref.label}:${ref.color}`)
    .join("\u0001");
  const key = `${editValue}\u0000${refsKey}`;
  if (key === prevRef.current.key) return prevRef.current.segments;

  const segments = session.getFormulaRefTextSegments(refs);
  prevRef.current = { key, segments };
  return segments;
}

export function useFormulaAutocomplete():
  { result: FormulaAutocompleteResult | null; activeIndex: number } {
  const editValue = useSpreadsheetStore((s) => s.editValue);
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  const editingSheetId = useSpreadsheetStore((s) => s.editingSheetId);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const formulaRefAnchor = useSpreadsheetStore((s) => s.formulaRefAnchor);
  const editorSelectionStart = useSpreadsheetStore((s) => s.editorSelectionStart);
  const editorSelectionEnd = useSpreadsheetStore((s) => s.editorSelectionEnd);
  const locale = useSpreadsheetStore((s) => s.locale);
  const functionLanguage = useSpreadsheetStore((s) => s.functionLanguage);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const namedRanges = useSpreadsheetStore((s) => s.namedRanges);
  const sheets = useSpreadsheetStore((s) => s.sheets);
  const tables = useSpreadsheetStore((s) => s.tables);
  const formulaAutocompleteIndex = useSpreadsheetStore((s) => s.formulaAutocompleteIndex);
  const formulaReady = useSpreadsheetStore((s) => s.formulaReady);
  const prevRef = useRef<{ key: string; result: FormulaAutocompleteResult | null }>({
    key: "",
    result: null,
  });

  if (!formulaReady || !editingCell || formulaRefAnchor || editorSelectionStart !== editorSelectionEnd) {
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
  const tablesKey = Object.entries(tables)
    .sort(([left], [right]) => left.localeCompare(right))
    .map(([tableId, table]) =>
      `${tableId}:${table.name}:${table.sheetId}:${table.range.start.row},${table.range.start.col}:${table.range.end.row},${table.range.end.col}:${
        table.columns.map((column) => `${column.id}:${column.name}`).join(",")
      }`
    )
    .join("\u0001");
  const editingCellKey = editingCell ? `${editingCell.row},${editingCell.col}` : "";
  const key = `${locale}\u0000${functionLanguage}\u0000${decimalSeparator}\u0000${editorSelectionEnd}\u0000${activeSheetId}\u0000${editingSheetId ?? ""}\u0000${editingCellKey}\u0000${sheetNamesKey}\u0000${namedRangesKey}\u0000${tablesKey}\u0000${editValue}`;
  if (key !== prevRef.current.key) {
    prevRef.current = {
      key,
      result: session.getFormulaAutocompleteResult(),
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
  const formulaRefAnchor = useSpreadsheetStore((s) => s.formulaRefAnchor);
  const editorSelectionStart = useSpreadsheetStore((s) => s.editorSelectionStart);
  const editorSelectionEnd = useSpreadsheetStore((s) => s.editorSelectionEnd);
  const locale = useSpreadsheetStore((s) => s.locale);
  const functionLanguage = useSpreadsheetStore((s) => s.functionLanguage);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const formulaReady = useSpreadsheetStore((s) => s.formulaReady);
  const prevRef = useRef<{ key: string; result: FormulaSignatureHelpResult | null }>({
    key: "",
    result: null,
  });

  if (!formulaReady || !editingCell || formulaRefAnchor || editorSelectionStart !== editorSelectionEnd) {
    if (prevRef.current.result !== null) {
      prevRef.current = { key: "", result: null };
    }
    return null;
  }

  const key = `${locale}\u0000${functionLanguage}\u0000${decimalSeparator}\u0000${editorSelectionEnd}\u0000${editValue}`;
  if (key !== prevRef.current.key) {
    prevRef.current = {
      key,
      result: session.getFormulaSignatureHelpResult(),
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
  return session.resolveFormulaSignatureOptionIndex(help, rawIndex, editValue) ?? -1;
}
