import { useState, useRef } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { useSheetNames, useActiveSheetId } from "../store/selectors";
import { useUiStrings } from "./ui-i18n";

export function SheetTabs() {
  const sheetNames = useSheetNames();
  const activeSheetId = useActiveSheetId();
  const setActiveSheet = useSpreadsheetStore((s) => s.setActiveSheet);
  const addSheet = useSpreadsheetStore((s) => s.addSheet);
  const removeSheet = useSpreadsheetStore((s) => s.removeSheet);
  const renameSheet = useSpreadsheetStore((s) => s.renameSheet);
  const { t } = useUiStrings();
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editName, setEditName] = useState("");
  const inputRef = useRef<HTMLInputElement>(null);

  return (
    <div className="flex items-center h-[30px] bg-gray-100 border-t border-gray-300 px-1 gap-1">
      {sheetNames.map(({ id, name }) => (
        <div
          key={id}
          data-testid="sheet-tab"
          className={`px-3 py-1 text-[12px] cursor-pointer select-none rounded-t border border-b-0
            ${id === activeSheetId ? "bg-white border-gray-300 font-medium" : "bg-gray-50 border-transparent hover:bg-gray-200"}`}
          onClick={() => setActiveSheet(id)}
          onDoubleClick={() => {
            setEditingId(id);
            setEditName(name);
            setTimeout(() => inputRef.current?.focus(), 0);
          }}
          onContextMenu={(e) => {
            e.preventDefault();
            if (sheetNames.length > 1 && confirm(t("sheet.deleteConfirm", { name }))) {
              removeSheet(id);
            }
          }}
        >
          {editingId === id ? (
            <input
              ref={inputRef}
              className="w-[60px] text-[12px] outline-none bg-transparent"
              value={editName}
              onChange={(e) => setEditName(e.target.value)}
              onBlur={() => {
                if (editName.trim()) renameSheet(id, editName.trim());
                setEditingId(null);
              }}
              onKeyDown={(e) => {
                if (e.key === "Enter") {
                  if (editName.trim()) renameSheet(id, editName.trim());
                  setEditingId(null);
                } else if (e.key === "Escape") {
                  setEditingId(null);
                }
              }}
              onClick={(e) => e.stopPropagation()}
            />
          ) : (
            name
          )}
        </div>
      ))}
      <button
        data-testid="add-sheet-button"
        className="px-2 py-1 text-[14px] text-gray-500 hover:text-gray-800 hover:bg-gray-200 rounded"
        onClick={addSheet}
        title={t("sheet.add")}
      >
        +
      </button>
    </div>
  );
}
