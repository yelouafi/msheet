import { useEffect, useRef } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { coordToLabel, cellKey } from "../core/cell-address";

export function FormulaBar() {
  const activeCell = useSpreadsheetStore((s) => s.selection.activeCell);
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  const editValue = useSpreadsheetStore((s) => s.editValue);
  const editCursorPos = useSpreadsheetStore((s) => s.editCursorPos);
  const setEditValue = useSpreadsheetStore((s) => s.setEditValue);
  const setEditCursorPos = useSpreadsheetStore((s) => s.setEditCursorPos);
  const startEditing = useSpreadsheetStore((s) => s.startEditing);
  const commitEdit = useSpreadsheetStore((s) => s.commitEdit);
  const cancelEdit = useSpreadsheetStore((s) => s.cancelEdit);
  const cellData = useSpreadsheetStore((s) => {
    const sheet = s.sheets[s.activeSheetId];
    return sheet?.cells[cellKey(s.selection.activeCell.row, s.selection.activeCell.col)];
  });

  const inputRef = useRef<HTMLInputElement>(null);
  const prevCursorPos = useRef(editCursorPos);
  const label = coordToLabel(activeCell);
  const displayValue = editingCell ? editValue : (cellData?.input ?? "");

  // Sync cursor position when formula ref is inserted
  useEffect(() => {
    if (inputRef.current && editingCell && editCursorPos !== prevCursorPos.current) {
      // Only set cursor if the formula bar input is focused
      if (document.activeElement === inputRef.current) {
        inputRef.current.setSelectionRange(editCursorPos, editCursorPos);
      }
      prevCursorPos.current = editCursorPos;
    }
  }, [editCursorPos, editValue, editingCell]);

  const handleCursorChange = () => {
    if (inputRef.current && editingCell) {
      const pos = inputRef.current.selectionStart ?? editValue.length;
      prevCursorPos.current = pos;
      setEditCursorPos(pos);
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
            }
          }}
          onKeyDown={(e) => {
            if (e.key === "Enter") {
              e.preventDefault();
              commitEdit();
            } else if (e.key === "Escape") {
              cancelEdit();
            }
          }}
        />
      </div>
    </div>
  );
}
