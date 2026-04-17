import { useEffect, useRef } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { cellValueToClipboardText } from "../engine/clipboard";
import { coordToLabel, cellKey } from "../engine/core/cell-address";

const FORMULA_BAR_HEIGHT = 28;

export function FormulaBar() {
  const activeCell = useSpreadsheetStore((s) => s.selection.activeCell);
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  const editValue = useSpreadsheetStore((s) => s.editValue);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const editingSheetId = useSpreadsheetStore((s) => s.editingSheetId);
  const setEditValue = useSpreadsheetStore((s) => s.setEditValue);
  const editorSelectionStart = useSpreadsheetStore((s) => s.editorSelectionStart);
  const editorSelectionEnd = useSpreadsheetStore((s) => s.editorSelectionEnd);
  const setEditorSelection = useSpreadsheetStore((s) => s.setEditorSelection);
  const startEditing = useSpreadsheetStore((s) => s.startEditing);
  const cellData = useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    return sheet?.cells[cellKey(s.selection.activeCell.row, s.selection.activeCell.col)];
  });

  const inputRef = useRef<HTMLTextAreaElement>(null);
  const lastKnownSelection = useRef({
    start: editorSelectionStart,
    end: editorSelectionEnd,
  });
  const isCrossSheet = editingCell && editingSheetId && activeSheetId !== editingSheetId;
  const label = coordToLabel(activeCell);
  const displayValue = editingCell
    ? editValue
    : (cellData?.input !== ""
      ? (cellData?.input ?? "")
      : cellValueToClipboardText(cellData?.value ?? null));

  // Focus formula bar when CellEditor is hidden during cross-sheet formula editing
  useEffect(() => {
    if (isCrossSheet && inputRef.current) {
      inputRef.current.focus();
    }
  }, [isCrossSheet]);

  // Sync cursor position when formula ref is inserted
  useEffect(() => {
    const input = inputRef.current;
    if (
      input &&
      editingCell &&
      (
        editorSelectionStart !== lastKnownSelection.current.start ||
        editorSelectionEnd !== lastKnownSelection.current.end
      )
    ) {
      if (isCrossSheet || document.activeElement === inputRef.current) {
        input.focus();
        input.setSelectionRange(editorSelectionStart, editorSelectionEnd);
      }
      lastKnownSelection.current = {
        start: editorSelectionStart,
        end: editorSelectionEnd,
      };
    }
  }, [editorSelectionStart, editorSelectionEnd, editValue, editingCell, isCrossSheet]);

  const handleCursorChange = () => {
    if (inputRef.current && editingCell) {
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

  return (
    <div
      data-testid="formula-bar"
      className="flex items-stretch border-b border-gray-300 bg-white"
      style={{ height: `${FORMULA_BAR_HEIGHT}px` }}
    >
      <div
        data-testid="active-cell-label"
        className="w-[80px] text-center text-[13px] font-medium border-r border-gray-300 bg-gray-50 h-full flex items-center justify-center select-none"
      >
        {label}
      </div>
      <div className="flex flex-1 items-start px-1">
        <span className="mr-1 select-none pt-1 text-[13px] italic text-gray-400">fx</span>
        <textarea
          ref={inputRef}
          aria-label="Formula bar"
          className="h-full flex-1 resize-none overflow-y-auto bg-transparent py-1 text-[13px] leading-5 outline-none whitespace-pre-wrap break-words"
          rows={1}
          spellCheck={false}
          style={{ height: `${FORMULA_BAR_HEIGHT}px` }}
          value={displayValue}
          onChange={(e) => {
            if (!editingCell) {
              startEditing(e.target.value);
            } else {
              setEditValue(e.target.value);
            }
            requestAnimationFrame(() => handleCursorChange());
          }}
          onKeyUp={handleCursorChange}
          onClick={handleCursorChange}
          onFocus={() => {
            if (!editingCell) {
              startEditing();
            } else {
              applySelectionFromStore();
            }
          }}
          onKeyDown={(e) => {
            const store = useSpreadsheetStore.getState();
            if (store.handleEditorKey({
              key: e.key,
              shift: e.shiftKey,
              meta: e.metaKey,
              ctrl: e.ctrlKey,
              alt: e.altKey,
            }, "formulaBar")) {
              e.preventDefault();
              e.stopPropagation();
            }
          }}
        />
      </div>
    </div>
  );
}
