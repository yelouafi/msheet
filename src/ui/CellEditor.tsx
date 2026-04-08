import { useEffect, useRef, useState } from "react";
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
  const inputRef = useRef<HTMLTextAreaElement>(null);
  const [measuredHeight, setMeasuredHeight] = useState<number | null>(null);
  const lastKnownSelection = useRef({
    start: editorSelectionStart,
    end: editorSelectionEnd,
  });
  const isVisible = editingCell !== null && activeSheetId === editingSheetId;
  const sheet = isVisible ? sheets[activeSheetId] : null;
  const bounds = sheet && editingCell ? getMergeBounds(sheet, editingCell) : null;
  const left = sheet && bounds ? getOffset(sheet.columnWidths, bounds.topLeft.col, DEFAULT_COL_WIDTH) : 0;
  const top = sheet && bounds ? getOffset(sheet.rowHeights, bounds.topLeft.row, DEFAULT_ROW_HEIGHT) : 0;
  const width = sheet && bounds
    ? getSpanSize(
        sheet.columnWidths,
        bounds.topLeft.col,
        bounds.bottomRight.col,
        DEFAULT_COL_WIDTH,
      )
    : DEFAULT_COL_WIDTH;
  const cellHeight = sheet && bounds
    ? getSpanSize(
        sheet.rowHeights,
        bounds.topLeft.row,
        bounds.bottomRight.row,
        DEFAULT_ROW_HEIGHT,
      )
    : DEFAULT_ROW_HEIGHT;
  const editorHeight = Math.max(cellHeight, measuredHeight ?? cellHeight);

  const resizeEditorToFitContent = () => {
    const input = inputRef.current;
    if (!input || !isVisible) return;

    input.style.height = "0px";
    const nextHeight = Math.max(cellHeight, input.scrollHeight);
    input.style.height = `${nextHeight}px`;
    setMeasuredHeight((current) => (current === nextHeight ? current : nextHeight));
  };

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
    if (!isVisible) {
      setMeasuredHeight(null);
      return;
    }

    resizeEditorToFitContent();
  }, [editValue, isVisible, cellHeight, width]);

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
  if (!editingCell || activeSheetId !== editingSheetId || !sheet || !bounds) return null;

  const syncSelectionToStore = () => {
    if (inputRef.current) {
      const start = inputRef.current.selectionStart ?? editValue.length;
      const end = inputRef.current.selectionEnd ?? start;
      lastKnownSelection.current = { start, end };
      setEditorSelection(start, end);
    }
  };

  const applySelectionFromStore = () => {
    const input = inputRef.current;
    if (!input) return;

    input.setSelectionRange(editorSelectionStart, editorSelectionEnd);
    lastKnownSelection.current = {
      start: editorSelectionStart,
      end: editorSelectionEnd,
    };
  };

  const hasColoredRefs = formulaRefs.length > 0;
  const segments = hasColoredRefs ? buildColoredSegments(editValue, formulaRefs) : [];

  return (
    <div
      className="absolute z-10"
      style={{
        left: `${left}px`,
        top: `${top}px`,
        width: `${width}px`,
        height: `${editorHeight}px`,
      }}
    >
      {/* Colored text overlay — visible but non-interactive */}
      {hasColoredRefs && (
        <div
          aria-hidden="true"
          className="absolute inset-0 pointer-events-none overflow-hidden border-2 border-blue-600 bg-white px-1 py-0.5 text-[13px] leading-5 whitespace-pre-wrap break-words"
        >
          {segments.map((seg, i) => (
            <span key={i} style={{ color: seg.color ?? "#000" }}>
              {seg.text}
            </span>
          ))}
        </div>
      )}
      {/* Actual input — transparent text when overlay is active */}
      <textarea
        ref={inputRef}
        aria-label="Cell editor"
        className="absolute left-0 top-0 w-full resize-none overflow-hidden border-2 border-blue-600 px-1 py-0.5 text-[13px] leading-5 outline-none whitespace-pre-wrap break-words"
        rows={1}
        spellCheck={false}
        style={{
          minHeight: `${cellHeight}px`,
          height: `${editorHeight}px`,
          color: hasColoredRefs ? "transparent" : "#000",
          caretColor: "#000",
          backgroundColor: hasColoredRefs ? "transparent" : "white",
        }}
        value={editValue}
        onChange={(e) => {
          setEditValue(e.target.value);
          requestAnimationFrame(() => {
            syncSelectionToStore();
            resizeEditorToFitContent();
          });
        }}
        onPointerDown={(e) => e.stopPropagation()}
        onKeyUp={syncSelectionToStore}
        onClick={syncSelectionToStore}
        onFocus={applySelectionFromStore}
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
