import { useEffect, useRef } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { coordToLabel, cellKey } from "../engine/core/cell-address";

export function FormulaBar() {
  const activeCell = useSpreadsheetStore((s) => s.selection.activeCell);
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  const editValue = useSpreadsheetStore((s) => s.editValue);
  const editCursorPos = useSpreadsheetStore((s) => s.editCursorPos);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const editingSheetId = useSpreadsheetStore((s) => s.editingSheetId);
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
    if (inputRef.current && editingCell && editCursorPos !== prevCursorPos.current) {
      if (isCrossSheet || document.activeElement === inputRef.current) {
        inputRef.current.focus();
        inputRef.current.setSelectionRange(editCursorPos, editCursorPos);
      }
      prevCursorPos.current = editCursorPos;
    }
  }, [editCursorPos, editValue, editingCell, isCrossSheet]);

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
            const store = useSpreadsheetStore.getState();

            // Formula ref arrow key handling (same as CellEditor)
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
