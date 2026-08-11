import { useCallback, useEffect, useRef, useState } from "react";
import type { SpreadsheetHiddenSheetReadModel } from "./spreadsheet-ui-session";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings } from "./ui-i18n";

interface UnhideSheetDialogProps {
  hiddenSheets: SpreadsheetHiddenSheetReadModel[];
  onClose(): void;
  onSubmit(sheetId: string): boolean;
}

export function UnhideSheetDialog({
  hiddenSheets,
  onClose,
  onSubmit,
}: UnhideSheetDialogProps) {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const selectRef = useRef<HTMLSelectElement>(null);
  const [sheetId, setSheetId] = useState(hiddenSheets[0]?.id ?? "");
  const [failed, setFailed] = useState(false);

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    selectRef.current?.focus();
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      closeDialog();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => document.removeEventListener("keydown", handleKeyDown);
  }, [closeDialog]);

  return (
    <div
      className="fixed inset-0 z-[120] flex items-center justify-center bg-black/25 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) closeDialog();
      }}
    >
      <form
        role="dialog"
        aria-modal="true"
        aria-label={t("sheet.unhideTitle")}
        data-testid="unhide-sheet-dialog"
        className="w-full max-w-[400px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          if (sheetId && onSubmit(sheetId)) closeDialog();
          else setFailed(true);
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">
          {t("sheet.unhideTitle")}
        </h2>
        <p className="mt-1 text-[12px] leading-5 text-gray-500">
          {t("sheet.unhideDescription")}
        </p>

        <label className="mt-4 block text-[12px] font-medium text-gray-700">
          {t("sheet.unhideSelection")}
          <select
            ref={selectRef}
            data-testid="unhide-sheet-select"
            className="mt-1 h-9 w-full rounded-lg border border-gray-300 bg-white px-3 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/20"
            value={sheetId}
            onChange={(event) => {
              setSheetId(event.target.value);
              setFailed(false);
            }}
          >
            {hiddenSheets.map((sheet) => (
              <option key={sheet.id} value={sheet.id}>{sheet.name}</option>
            ))}
          </select>
        </label>

        {failed ? (
          <p role="alert" className="mt-3 rounded-lg bg-red-50 px-3 py-2 text-[12px] text-red-700">
            {t("sheet.unhideFailed")}
          </p>
        ) : null}

        <div className="mt-5 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
            onClick={closeDialog}
          >
            {t("sheet.cancel")}
          </button>
          <button
            type="submit"
            data-testid="unhide-sheet-submit"
            className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800"
          >
            {t("sheet.unhide")}
          </button>
        </div>
      </form>
    </div>
  );
}
