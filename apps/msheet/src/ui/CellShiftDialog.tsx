import { useCallback, useEffect, useId, useRef, useState } from "react";
import type { SpreadsheetStructuralCommand } from "./spreadsheet-ui-session";
import { useCellShiftDialogModel } from "./use-cell-shift-dialog-model";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

interface CellShiftDialogProps {
  mode: "delete" | "insert";
  onClose: () => void;
}

const SHIFT_LABELS = {
  down: "cellShift.shiftDown",
  right: "cellShift.shiftRight",
  up: "cellShift.shiftUp",
  left: "cellShift.shiftLeft",
} as const satisfies Record<"down" | "left" | "right" | "up", UiMessageKey>;

export function CellShiftDialog({ mode, onClose }: CellShiftDialogProps) {
  const { t } = useUiStrings();
  const { actions, viewModel } = useCellShiftDialogModel(mode);
  const returnFocusToGrid = useGridFocusReturn();
  const titleId = useId();
  const firstOptionRef = useRef<HTMLInputElement>(null);
  const [shift, setShift] = useState<"down" | "left" | "right" | "up">(
    viewModel.defaultShift,
  );

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    firstOptionRef.current?.focus();
  }, []);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      closeDialog();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => document.removeEventListener("keydown", handleKeyDown);
  }, [closeDialog]);

  const submit = () => {
    const command = {
      kind: mode === "insert" ? "insertCells" : "deleteCells",
      shift,
    } as Extract<SpreadsheetStructuralCommand, { kind: "deleteCells" | "insertCells" }>;
    if (actions.dispatchCommand(command)) closeDialog();
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/25 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) closeDialog();
      }}
    >
      <form
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
        className="w-full max-w-[320px] rounded-xl border border-gray-200 bg-white p-4 shadow-[0_18px_48px_rgba(15,23,42,0.22)]"
        onSubmit={(event) => {
          event.preventDefault();
          submit();
        }}
      >
        <h2 id={titleId} className="text-[16px] font-semibold text-gray-900">
          {t(mode === "insert" ? "cellShift.insertTitle" : "cellShift.deleteTitle")}
        </h2>

        <fieldset className="mt-3 overflow-hidden rounded-lg border border-gray-200">
          <legend className="sr-only">
            {t("cellShift.chooseShift")}
          </legend>
          {viewModel.options.map((option, index) => (
            <label
              key={option.shift}
              className={`flex h-10 items-center gap-2.5 px-3 text-[13px] ${
                index > 0 ? "border-t border-gray-200 " : ""
              }${
                option.enabled
                  ? "cursor-pointer text-gray-800 hover:bg-gray-50"
                  : "cursor-not-allowed bg-gray-50 text-gray-400"
              }`}
            >
              <input
                ref={index === 0 ? firstOptionRef : undefined}
                type="radio"
                name={`cell-shift-${mode}`}
                value={option.shift}
                checked={shift === option.shift}
                disabled={!option.enabled}
                onChange={() => setShift(option.shift)}
              />
              {t(SHIFT_LABELS[option.shift])}
            </label>
          ))}
        </fieldset>

        <div className="mt-4 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg bg-gray-100 px-3 py-1.5 text-[13px] text-gray-800 hover:bg-gray-200"
            onClick={closeDialog}
          >
            {t("cellShift.cancel")}
          </button>
          <button
            type="submit"
            disabled={!viewModel.enabled}
            className="rounded-lg bg-green-700 px-4 py-1.5 text-[13px] font-medium text-white hover:bg-green-800 disabled:cursor-not-allowed disabled:bg-gray-300"
          >
            {t(mode === "insert" ? "cellShift.insert" : "cellShift.delete")}
          </button>
        </div>
      </form>
    </div>
  );
}
