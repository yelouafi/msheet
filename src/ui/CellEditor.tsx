import { useEffect, useRef } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { useFormulaRefs } from "../store/selectors";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "../engine/config";
import { getFormulaInputParts } from "../engine/formula/input";
import type { FormulaRef } from "../engine/formula/ref-highlight";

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
  const editCursorPos = useSpreadsheetStore((s) => s.editCursorPos);
  const setEditValue = useSpreadsheetStore((s) => s.setEditValue);
  const setEditCursorPos = useSpreadsheetStore((s) => s.setEditCursorPos);
  const commitEdit = useSpreadsheetStore((s) => s.commitEdit);
  const cancelEdit = useSpreadsheetStore((s) => s.cancelEdit);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const editingSheetId = useSpreadsheetStore((s) => s.editingSheetId);
  const sheets = useSpreadsheetStore((s) => s.sheets);
  const formulaRefs = useFormulaRefs();
  const inputRef = useRef<HTMLInputElement>(null);
  const lastKnownCursorPos = useRef(editCursorPos);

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
    if (inputRef.current && editingCell && editCursorPos !== lastKnownCursorPos.current && activeSheetId === editingSheetId) {
      // Only update cursor if CellEditor already has focus (don't steal from formula bar)
      if (document.activeElement === inputRef.current) {
        inputRef.current.setSelectionRange(editCursorPos, editCursorPos);
      }
      lastKnownCursorPos.current = editCursorPos;
    }
  }, [editCursorPos, editingCell, activeSheetId, editingSheetId]);

  // Hide in-cell editor when viewing a different sheet during cross-sheet formula editing
  if (!editingCell || activeSheetId !== editingSheetId) return null;

  const sheet = sheets[activeSheetId];

  let left = 0;
  for (let c = 0; c < editingCell.col; c++) {
    left += sheet.columnWidths[c] ?? DEFAULT_COL_WIDTH;
  }
  let top = 0;
  for (let r = 0; r < editingCell.row; r++) {
    top += sheet.rowHeights[r] ?? DEFAULT_ROW_HEIGHT;
  }
  const width = sheet.columnWidths[editingCell.col] ?? DEFAULT_COL_WIDTH;
  const height = sheet.rowHeights[editingCell.row] ?? DEFAULT_ROW_HEIGHT;

  const syncCursorToStore = () => {
    if (inputRef.current) {
      const pos = inputRef.current.selectionStart ?? editValue.length;
      lastKnownCursorPos.current = pos;
      setEditCursorPos(pos);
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
          requestAnimationFrame(() => syncCursorToStore());
        }}
        onKeyUp={syncCursorToStore}
        onClick={syncCursorToStore}
        onKeyDown={(e) => {
          const store = useSpreadsheetStore.getState();

          if (store.isFormulaMode() && store.isAtRefInsertPoint()) {
            const arrowMap: Record<string, [number, number]> = {
              ArrowUp: [-1, 0], ArrowDown: [1, 0],
              ArrowLeft: [0, -1], ArrowRight: [0, 1],
            };
            const delta = arrowMap[e.key];
            if (delta) {
              e.preventDefault();
              e.stopPropagation();
              store.moveFormulaRef(delta[0], delta[1], e.shiftKey);
              return;
            }
          }

          if (store.formulaRefAnchor && e.key !== "Shift") {
            store.finishFormulaRef();
          }

          if (e.key === "Enter") {
            e.preventDefault();
            e.stopPropagation();
            commitEdit();
            const s = useSpreadsheetStore.getState();
            const { activeCell } = s.selection;
            s.setActiveCell({ row: activeCell.row + 1, col: activeCell.col });
          } else if (e.key === "Tab") {
            e.preventDefault();
            e.stopPropagation();
            commitEdit();
            const s = useSpreadsheetStore.getState();
            const { activeCell } = s.selection;
            if (e.shiftKey) {
              s.setActiveCell({ row: activeCell.row, col: Math.max(0, activeCell.col - 1) });
            } else {
              s.setActiveCell({ row: activeCell.row, col: activeCell.col + 1 });
            }
          } else if (e.key === "Escape") {
            e.stopPropagation();
            cancelEdit();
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
