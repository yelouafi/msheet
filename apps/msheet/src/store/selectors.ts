import { useRef } from "react";
import { session } from "./spreadsheet-runtime";
import { useSpreadsheetStore } from "./spreadsheet-store";
import type {
  CellCoord,
  CellData,
  CellFormat,
  FormulaAutocompleteResult,
  FormulaRef,
  FormulaRefTextSegment,
  FormulaSignatureHelpResult,
  MergeSelectionMode,
  RectBounds,
} from "@msheet/session";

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

export function useActiveCellFormat(): CellFormat | undefined {
  return useSpreadsheetStore(() => session.getActiveCellData()?.format);
}

export function useActiveCellLabel(): string {
  return useSpreadsheetStore(() => session.getActiveCellLabel());
}

export function useActiveCellInput(): string {
  return useSpreadsheetStore(() => session.getActiveCellData()?.input ?? "");
}

export function useActiveCellValue(): CellData["value"] | null {
  return useSpreadsheetStore(() => session.getActiveCellData()?.value ?? null);
}

export function useHasSingleSelectionRange(): boolean {
  return useSpreadsheetStore(() => session.hasSingleSelectionRange());
}

export function useCanMergeSelection(mode: MergeSelectionMode): boolean {
  return useSpreadsheetStore(() => session.canMergeSelection(mode));
}

export function useHasMergeInSelection(): boolean {
  return useSpreadsheetStore(() => session.hasMergeInSelection());
}

export function useHasBorderInSelection(): boolean {
  return useSpreadsheetStore(() => session.hasBorderInSelection());
}

function areCellCoordsEqual(left: CellCoord, right: CellCoord): boolean {
  return left.row === right.row && left.col === right.col;
}

function areRectBoundsEqual(left: RectBounds, right: RectBounds): boolean {
  return (
    areCellCoordsEqual(left.topLeft, right.topLeft) &&
    areCellCoordsEqual(left.bottomRight, right.bottomRight)
  );
}

export function useVisibleEditingCellMergeBounds(): RectBounds | null {
  const prevRef = useRef<RectBounds | null>(null);
  return useSpreadsheetStore((s) => {
    if (!s.editingCell || s.activeSheetId !== s.editingSheetId) {
      if (prevRef.current !== null) {
        prevRef.current = null;
      }
      return null;
    }

    const next = session.getCellMergeBounds(s.editingCell.row, s.editingCell.col);
    if (prevRef.current && areRectBoundsEqual(prevRef.current, next)) {
      return prevRef.current;
    }
    prevRef.current = next;
    return next;
  });
}

export function useVisibleEditingCellData(): CellData | undefined {
  const prevRef = useRef<CellData | undefined>(undefined);
  return useSpreadsheetStore((s) => {
    if (!s.editingCell || s.activeSheetId !== s.editingSheetId) {
      if (prevRef.current !== undefined) {
        prevRef.current = undefined;
      }
      return undefined;
    }

    const next = session.getStableEffectiveCellData(
      s.editingCell.row,
      s.editingCell.col,
      prevRef.current,
    );
    prevRef.current = next;
    return next;
  });
}

export function useFormulaArgumentSeparator(): string {
  return useSpreadsheetStore(() => session.getFormulaArgumentSeparator());
}

type SpillAnchorState = Extract<NonNullable<CellData["spill"]>, { kind: "anchor" }>;

export interface SelectionSpillAnchor {
  coord: CellCoord;
  state: SpillAnchorState;
}

export function useSelectionSpillAnchor(): SelectionSpillAnchor | null {
  const prevRef = useRef<SelectionSpillAnchor | null>(null);
  return useSpreadsheetStore((s) => {
    const activeCellData = session.getStoredCellData(
      s.selection.activeCell.row,
      s.selection.activeCell.col,
    );
    const spillAnchorCoord = activeCellData?.spill?.kind === "anchor"
      ? s.selection.activeCell
      : activeCellData?.spill?.kind === "child"
        ? activeCellData.spill.anchor
        : null;
    if (!spillAnchorCoord) {
      if (prevRef.current !== null) {
        prevRef.current = null;
      }
      return null;
    }

    const spillAnchorCell = spillAnchorCoord === s.selection.activeCell
      ? activeCellData
      : session.getStoredCellData(spillAnchorCoord.row, spillAnchorCoord.col);
    const spillAnchorData = spillAnchorCell?.spill?.kind === "anchor"
      ? spillAnchorCell.spill
      : null;
    if (!spillAnchorData) {
      if (prevRef.current !== null) {
        prevRef.current = null;
      }
      return null;
    }

    const previous = prevRef.current;
    if (
      previous &&
      areCellCoordsEqual(previous.coord, spillAnchorCoord) &&
      previous.state === spillAnchorData
    ) {
      return previous;
    }

    const next = {
      coord: { ...spillAnchorCoord },
      state: spillAnchorData,
    };
    prevRef.current = next;
    return next;
  });
}

/** Returns formula refs when editing a formula, memoized by editValue */
export function useFormulaRefs(): FormulaRef[] {
  const editValue = useSpreadsheetStore((s) => s.editValue);
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  const locale = useSpreadsheetStore((s) => s.locale);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const namedRanges = useSpreadsheetStore((s) => s.namedRanges);
  const sheetNames = useSheetNames();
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
  const sheetNamesKey = sheetNames
    .map(({ id, name }) => `${id}:${name}`)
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
  const prevRef = useRef<{ key: string; result: FormulaSignatureHelpResult | null }>({
    key: "",
    result: null,
  });

  if (!editingCell || formulaRefAnchor || editorSelectionStart !== editorSelectionEnd) {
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
