import { useEffect, useRef } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { coordToLabel, cellKey } from "../engine/core/cell-address";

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

  const inputRef = useRef<HTMLInputElement>(null);
  const lastKnownSelection = useRef({
    start: editorSelectionStart,
    end: editorSelectionEnd,
  });
  const isCrossSheet = editingCell && editingSheetId && activeSheetId !== editingSheetId;
  const label = coordToLabel(activeCell);
  const displayValue = editingCell ? editValue : (cellData?.input ?? "");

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

  return (
    <div className="flex items-center h-[28px] border-b border-gray-300 bg-white">
      <div className="w-[80px] text-center text-[13px] font-medium border-r border-gray-300 bg-gray-50 h-full flex items-center justify-center select-none">
        {label}
      </div>
      <div className="flex-1 flex items-center px-1">
        <span className="text-gray-400 text-[13px] mr-1 select-none italic">fx</span>
        <input
          ref={inputRef}
          aria-label="Formula bar"
          className="flex-1 h-full outline-none text-[13px] bg-transparent"
          value={displayValue}
          onChange={(e) => {
            if (!editingCell) {
              startEditing(e.target.value);
            } else {
              setEditValue(e.target.value);
            }
            setTimeout(() => handleCursorChange(), 0);
          }}
          onKeyUp={handleCursorChange}
          onClick={handleCursorChange}
          onFocus={() => {
            if (!editingCell) {
              startEditing();
            } else {
              handleCursorChange();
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
