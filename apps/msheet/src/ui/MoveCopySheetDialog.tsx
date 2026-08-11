import { useCallback, useEffect, useRef, useState } from "react";
import type { SpreadsheetMoveCopySheetReadModel } from "./spreadsheet-ui-session";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings } from "./ui-i18n";

interface MoveCopySheetDialogProps {
  model: SpreadsheetMoveCopySheetReadModel;
  onClose(): void;
  onSubmit(copy: boolean, targetIndex: number): boolean;
}

export function MoveCopySheetDialog({
  model,
  onClose,
  onSubmit,
}: MoveCopySheetDialogProps) {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const selectRef = useRef<HTMLSelectElement>(null);
  const [copy, setCopy] = useState(!model.canMove);
  const [targetIndex, setTargetIndex] = useState(model.defaultTargetIndex);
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
        aria-label={t("sheet.moveCopyTitle")}
        data-testid="move-copy-sheet-dialog"
        className="w-full max-w-[420px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          if (onSubmit(copy, targetIndex)) closeDialog();
          else setFailed(true);
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">
          {t("sheet.moveCopyTitle")}
        </h2>
        <p className="mt-1 text-[12px] leading-5 text-gray-500">
          {t("sheet.moveCopyDescription", { name: model.sheetName })}
        </p>

        <label className="mt-4 block text-[12px] font-medium text-gray-700">
          {t("sheet.moveCopyPosition")}
          <select
            ref={selectRef}
            data-testid="move-copy-sheet-position"
            className="mt-1 h-9 w-full rounded-lg border border-gray-300 bg-white px-3 text-[13px] text-gray-900 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-700/20"
            value={targetIndex}
            onChange={(event) => {
              setTargetIndex(Number(event.target.value));
              setFailed(false);
            }}
          >
            {model.positions.map((position) => (
              <option key={position.targetIndex} value={position.targetIndex}>
                {position.beforeSheetName
                  ? t("sheet.moveCopyBefore", { name: position.beforeSheetName })
                  : t("sheet.moveCopyEnd")}
              </option>
            ))}
          </select>
        </label>

        <label className="mt-4 flex items-center gap-2 text-[13px] text-gray-800">
          <input
            type="checkbox"
            data-testid="move-copy-sheet-copy"
            checked={copy}
            disabled={!model.canMove}
            onChange={(event) => {
              setCopy(event.target.checked);
              setFailed(false);
            }}
          />
          {t("sheet.createCopy")}
        </label>

        {failed ? (
          <p role="alert" className="mt-3 rounded-lg bg-red-50 px-3 py-2 text-[12px] text-red-700">
            {t("sheet.moveCopyFailed")}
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
            data-testid="move-copy-sheet-submit"
            className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800"
          >
            {copy ? t("sheet.copy") : t("sheet.move")}
          </button>
        </div>
      </form>
    </div>
  );
}
