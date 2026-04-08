import { useEffect, useRef } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { useFormulaRefs } from "../store/selectors";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "../engine/config";
import { getFormulaInputParts } from "../engine/formula/input";
import type { FormulaRef } from "../engine/formula/ref-highlight";
import { getMergeBounds } from "../engine/merge-model";
import { getOffset, getSpanSize } from "./grid-metrics";

function buildColoredSegments(editValue: string, refs: FormulaRef[]): { text: string; color?: string }[] {
  const formula = getFormulaInputParts(editValue);
  if (!formula || refs.length === 0) {
    return [{ text: editValue }];
  }

  const segments: { text: string; color?: string }[] = [];
  const body = formula.expression;
  let pos = 0;

  if (formula.prefixIndex > 0) {
    segments.push({ text: editValue.slice(0, formula.prefixIndex) });
  }
  segments.push({ text: formula.prefix });

  for (const ref of refs) {
    if (ref.start > pos) {
      segments.push({ text: body.slice(pos, ref.start) });
    }
    segments.push({ text: ref.label, color: ref.color });
    pos = ref.end;
  }
  if (pos < body.length) {
    segments.push({ text: body.slice(pos) });
  }

  return segments;
}

export function CellEditor() {
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  const editValue = useSpreadsheetStore((s) => s.editValue);
  const setEditValue = useSpreadsheetStore((s) => s.setEditValue);
  const editorSelectionStart = useSpreadsheetStore((s) => s.editorSelectionStart);
  const editorSelectionEnd = useSpreadsheetStore((s) => s.editorSelectionEnd);
  const setEditorSelection = useSpreadsheetStore((s) => s.setEditorSelection);
  const commitEdit = useSpreadsheetStore((s) => s.commitEdit);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const editingSheetId = useSpreadsheetStore((s) => s.editingSheetId);
  const sheets = useSpreadsheetStore((s) => s.sheets);
  const formulaRefs = useFormulaRefs();
  const inputRef = useRef<HTMLInputElement>(null);
  const lastKnownSelection = useRef({
    start: editorSelectionStart,
    end: editorSelectionEnd,
  });

  useEffect(() => {
    if (editingCell && inputRef.current && activeSheetId === editingSheetId) {
      // Don't steal focus from formula bar or other inputs
      const active = document.activeElement;
      if (!(active instanceof HTMLInputElement || active instanceof HTMLTextAreaElement)) {
        inputRef.current.focus();
      }
    }
  }, [editingCell, activeSheetId, editingSheetId]);

  useEffect(() => {
    const input = inputRef.current;
    if (
      input &&
      editingCell &&
      activeSheetId === editingSheetId &&
      (
        editorSelectionStart !== lastKnownSelection.current.start ||
        editorSelectionEnd !== lastKnownSelection.current.end
      )
    ) {
      // Only update cursor if CellEditor already has focus (don't steal from formula bar)
      if (document.activeElement === input) {
        input.setSelectionRange(editorSelectionStart, editorSelectionEnd);
      }
      lastKnownSelection.current = {
        start: editorSelectionStart,
        end: editorSelectionEnd,
      };
    }
  }, [editorSelectionStart, editorSelectionEnd, editingCell, activeSheetId, editingSheetId]);

  // Hide in-cell editor when viewing a different sheet during cross-sheet formula editing
  if (!editingCell || activeSheetId !== editingSheetId) return null;

  const sheet = sheets[activeSheetId];
  const bounds = getMergeBounds(sheet, editingCell);
  const left = getOffset(sheet.columnWidths, bounds.topLeft.col, DEFAULT_COL_WIDTH);
  const top = getOffset(sheet.rowHeights, bounds.topLeft.row, DEFAULT_ROW_HEIGHT);
  const width = getSpanSize(
    sheet.columnWidths,
    bounds.topLeft.col,
    bounds.bottomRight.col,
    DEFAULT_COL_WIDTH,
  );
  const height = getSpanSize(
    sheet.rowHeights,
    bounds.topLeft.row,
    bounds.bottomRight.row,
    DEFAULT_ROW_HEIGHT,
  );

  const syncSelectionToStore = () => {
    if (inputRef.current) {
      const start = inputRef.current.selectionStart ?? editValue.length;
      const end = inputRef.current.selectionEnd ?? start;
      lastKnownSelection.current = { start, end };
      setEditorSelection(start, end);
    }
  };

  const hasColoredRefs = formulaRefs.length > 0;
  const segments = hasColoredRefs ? buildColoredSegments(editValue, formulaRefs) : [];

  return (
    <div
      className="absolute z-10"
      style={{ left: `${left}px`, top: `${top}px`, width: `${width}px`, height: `${height}px` }}
    >
      {/* Colored text overlay — visible but non-interactive */}
      {hasColoredRefs && (
        <div
          className="absolute inset-0 pointer-events-none px-1 text-[13px] whitespace-nowrap overflow-hidden bg-white border-2 border-blue-600"
          style={{ lineHeight: `${height - 4}px` }}
        >
          {segments.map((seg, i) => (
            <span key={i} style={{ color: seg.color ?? "#000" }}>
              {seg.text}
            </span>
          ))}
        </div>
      )}
      {/* Actual input — transparent text when overlay is active */}
      <input
        ref={inputRef}
        aria-label="Cell editor"
        className="absolute inset-0 border-2 border-blue-600 outline-none px-1 text-[13px]"
        style={{
          lineHeight: `${height - 4}px`,
          color: hasColoredRefs ? "transparent" : "#000",
          caretColor: "#000",
          backgroundColor: hasColoredRefs ? "transparent" : "white",
        }}
        value={editValue}
        onChange={(e) => {
          setEditValue(e.target.value);
          requestAnimationFrame(() => syncSelectionToStore());
        }}
        onKeyUp={syncSelectionToStore}
        onClick={syncSelectionToStore}
        onFocus={syncSelectionToStore}
        onKeyDown={(e) => {
          const store = useSpreadsheetStore.getState();
          if (store.handleEditorKey({
            key: e.key,
            shift: e.shiftKey,
            meta: e.metaKey,
            ctrl: e.ctrlKey,
            alt: e.altKey,
          }, "cell")) {
            e.preventDefault();
            e.stopPropagation();
          }
        }}
        onBlur={() => {
          setTimeout(() => {
            const s = useSpreadsheetStore.getState();
            if (!s.editingCell) return;
            if (s.isFormulaMode()) return;
            commitEdit();
          }, 150);
        }}
      />
    </div>
  );
}
