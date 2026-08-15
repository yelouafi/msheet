import { useCallback, useEffect, useId, useRef, useState } from "react";
import {
  DEFAULT_SPREADSHEET_PASTE_SPECIAL_OPTIONS,
  normalizeSpreadsheetPasteSpecialOptions,
  type SpreadsheetPasteSpecialMode,
  type SpreadsheetPasteSpecialOperation,
  type SpreadsheetPasteSpecialOptions,
} from "./spreadsheet-ui-session";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { usePasteSpecialDialogModel } from "./use-paste-special-dialog-model";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

interface PasteSpecialDialogProps {
  onClose: () => void;
}

const MODE_LABELS = {
  values: "toolbar.pasteSpecial.values",
  formula: "toolbar.pasteSpecial.formulas",
  formats: "toolbar.pasteSpecial.formats",
  validation: "toolbar.pasteSpecial.validation",
  "column-width": "toolbar.pasteSpecial.columnWidths",
} as const satisfies Record<SpreadsheetPasteSpecialMode, UiMessageKey>;

const OPERATION_LABELS = {
  none: "pasteSpecial.operation.none",
  add: "pasteSpecial.operation.add",
  subtract: "pasteSpecial.operation.subtract",
  multiply: "pasteSpecial.operation.multiply",
  divide: "pasteSpecial.operation.divide",
} as const satisfies Record<SpreadsheetPasteSpecialOperation, UiMessageKey>;

export function PasteSpecialDialog({ onClose }: PasteSpecialDialogProps) {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const titleId = useId();
  const defaultOptionRef = useRef<HTMLInputElement>(null);
  const [options, setOptions] = useState<SpreadsheetPasteSpecialOptions>({
    ...DEFAULT_SPREADSHEET_PASTE_SPECIAL_OPTIONS,
  });
  const { actions, viewModel } = usePasteSpecialDialogModel(options);

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    defaultOptionRef.current?.focus();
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

  const updateOptions = (patch: Partial<SpreadsheetPasteSpecialOptions>) => {
    setOptions((current) => normalizeSpreadsheetPasteSpecialOptions({
      ...current,
      ...patch,
    }));
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/25 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) closeDialog();
      }}
    >
      <form
        data-testid="paste-special-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
        className="w-full max-w-[430px] rounded-xl border border-gray-200 bg-white p-4 shadow-[0_18px_48px_rgba(15,23,42,0.22)]"
        onSubmit={(event) => {
          event.preventDefault();
          if (viewModel.enabled && actions.dispatchCommand()) closeDialog();
        }}
      >
        <h2 id={titleId} className="text-[16px] font-semibold text-gray-900">
          {t("pasteSpecial.title")}
        </h2>
        <p className="mt-1 text-[12px] text-gray-500">
          {t("pasteSpecial.rangeSummary", {
            source: viewModel.sourceRangeLabel,
            target: viewModel.targetRangeLabel,
          })}
        </p>

        <div className="mt-4 grid gap-4 sm:grid-cols-2">
          <fieldset className="overflow-hidden rounded-lg border border-gray-200">
            <legend className="px-2 text-[12px] font-medium text-gray-600">
              {t("pasteSpecial.pasteType")}
            </legend>
            {viewModel.pasteTypeOptions.map((option, index) => (
              <label
                key={option.mode}
                className={`flex h-9 items-center gap-2 px-3 text-[13px] ${
                  index > 0 ? "border-t border-gray-100 " : ""
                }${option.enabled ? "cursor-pointer text-gray-800 hover:bg-gray-50" : "text-gray-400"}`}
              >
                <input
                  ref={option.mode === "values" ? defaultOptionRef : undefined}
                  data-testid={`paste-special-mode-${option.mode}`}
                  type="radio"
                  name="paste-special-mode"
                  checked={viewModel.options.mode === option.mode}
                  disabled={!option.enabled}
                  onChange={() => updateOptions({ mode: option.mode })}
                />
                {t(MODE_LABELS[option.mode])}
              </label>
            ))}
          </fieldset>

          <fieldset className="overflow-hidden rounded-lg border border-gray-200">
            <legend className="px-2 text-[12px] font-medium text-gray-600">
              {t("pasteSpecial.operation")}
            </legend>
            {viewModel.operationOptions.map((option, index) => (
              <label
                key={option.operation}
                className={`flex h-9 items-center gap-2 px-3 text-[13px] ${
                  index > 0 ? "border-t border-gray-100 " : ""
                }${option.enabled ? "cursor-pointer text-gray-800 hover:bg-gray-50" : "text-gray-400"}`}
              >
                <input
                  data-testid={`paste-special-operation-${option.operation}`}
                  type="radio"
                  name="paste-special-operation"
                  checked={viewModel.options.operation === option.operation}
                  disabled={!option.enabled}
                  onChange={() => updateOptions({ operation: option.operation })}
                />
                {t(OPERATION_LABELS[option.operation])}
              </label>
            ))}
          </fieldset>
        </div>

        <div className="mt-4 grid gap-2 rounded-lg border border-gray-200 p-3 text-[13px] text-gray-800 sm:grid-cols-2">
          <label className={viewModel.skipBlanksEnabled ? "cursor-pointer" : "text-gray-400"}>
            <input
              data-testid="paste-special-skip-blanks"
              className="mr-2"
              type="checkbox"
              checked={viewModel.options.skipBlanks}
              disabled={!viewModel.skipBlanksEnabled}
              onChange={(event) => updateOptions({ skipBlanks: event.target.checked })}
            />
            {t("pasteSpecial.skipBlanks")}
          </label>
          <label className={viewModel.transposeEnabled ? "cursor-pointer" : "text-gray-400"}>
            <input
              data-testid="paste-special-transpose"
              className="mr-2"
              type="checkbox"
              checked={viewModel.options.transpose}
              disabled={!viewModel.transposeEnabled}
              onChange={(event) => updateOptions({ transpose: event.target.checked })}
            />
            {t("pasteSpecial.transpose")}
          </label>
        </div>

        <div className="mt-4 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg bg-gray-100 px-3 py-1.5 text-[13px] text-gray-800 hover:bg-gray-200"
            onClick={closeDialog}
          >
            {t("pasteSpecial.cancel")}
          </button>
          <button
            data-testid="paste-special-apply"
            type="submit"
            disabled={!viewModel.enabled}
            className="rounded-lg bg-green-700 px-4 py-1.5 text-[13px] font-medium text-white hover:bg-green-800 disabled:cursor-not-allowed disabled:bg-gray-300"
          >
            {t("pasteSpecial.apply")}
          </button>
        </div>
      </form>
    </div>
  );
}
