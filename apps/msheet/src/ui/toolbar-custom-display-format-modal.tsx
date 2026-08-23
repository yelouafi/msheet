import {
  useCallback,
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import {
  DEFAULT_CUSTOM_FORMAT_PREVIEW_CELL,
  formatDisplayFormatPreview,
  type CellReadView,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings } from "./ui-i18n";

interface CustomDisplayFormatModalProps {
  initialValue: string;
  locale?: string;
  functionLanguage?: SpreadsheetSettings["functionLanguage"];
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: string;
  thousandsSeparator: string;
  previewCell?: CellReadView;
  previewCellLabel: string;
  onCancel: () => void;
  onSave: (value: string | undefined) => void;
}

export function CustomDisplayFormatModal({
  initialValue,
  locale,
  functionLanguage,
  dateOrderPreference,
  decimalSeparator,
  thousandsSeparator,
  previewCell,
  previewCellLabel,
  onCancel,
  onSave,
}: CustomDisplayFormatModalProps) {
  const { t } = useUiStrings();
  const dialogId = useId();
  const inputId = useId();
  const inputRef = useRef<HTMLInputElement>(null);
  const returnFocusToGrid = useGridFocusReturn();
  const [draft, setDraft] = useState(initialValue);

  const closeModal = useCallback(() => {
    onCancel();
    returnFocusToGrid();
  }, [onCancel, returnFocusToGrid]);

  useEffect(() => {
    setDraft(initialValue);
  }, [initialValue]);

  useEffect(() => {
    inputRef.current?.focus();
    inputRef.current?.select();
  }, []);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") closeModal();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [closeModal]);

  const handleApply = () => {
    const trimmed = draft.trim();
    onSave(trimmed || undefined);
    returnFocusToGrid();
  };
  const trimmedDraft = draft.trim();
  const previewBaseCell = previewCell && previewCell.input.trim() !== ""
    ? previewCell
    : DEFAULT_CUSTOM_FORMAT_PREVIEW_CELL;
  const previewSourceLabel = previewBaseCell === previewCell ? previewCellLabel : undefined;
  const previewDisplay = formatDisplayFormatPreview(
    previewBaseCell,
    trimmedDraft || (previewBaseCell.format?.displayFormat ?? ""),
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
    functionLanguage,
  );

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/30 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) closeModal();
      }}
    >
      <form
        id={dialogId}
        role="dialog"
        aria-modal="true"
        aria-label={t("toolbar.customFormat.dialogLabel")}
        className="w-full max-w-[480px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          handleApply();
        }}
      >
        <div className="flex items-center justify-between">
          <h2 className="text-[18px] font-semibold text-gray-900">{t("toolbar.customFormat.title")}</h2>
          <button
            type="button"
            className="rounded-md px-2 py-1 text-[13px] text-gray-500 hover:bg-gray-100"
            onClick={closeModal}
            aria-label={t("toolbar.customFormat.close")}
          >
            {t("toolbar.customFormat.close")}
          </button>
        </div>
        <div className="mt-4 space-y-3">
          <p className="text-[13px] leading-5 text-gray-600">
            {t("toolbar.customFormat.description")}
          </p>
          <label className="block" htmlFor={inputId}>
            <span className="mb-1 block text-[13px] font-medium text-gray-700">
              {t("toolbar.customFormat.formatPattern")}
            </span>
            <input
              id={inputId}
              ref={inputRef}
              type="text"
              className="h-[38px] w-full rounded-lg border border-gray-300 px-3 text-[14px] text-gray-800"
              value={draft}
              placeholder="#,##0.00"
              onChange={(event) => setDraft(event.target.value)}
            />
          </label>
          <p className="text-[12px] text-gray-500">
            {t("toolbar.customFormat.examples")} <code>#,##0.00</code>, <code>0.00%</code>, <code>yyyy-mm-dd</code>, <code>[h]:mm:ss</code>
          </p>
          <div className="rounded-xl border border-gray-200 bg-gray-50 px-3 py-2.5">
            <div className="flex items-center justify-between gap-3">
              <span className="text-[12px] font-medium uppercase tracking-[0.08em] text-gray-500">
                {t("toolbar.customFormat.preview")}
              </span>
              <span className="text-[12px] text-gray-500">
                {previewSourceLabel === undefined
                  ? t("toolbar.customFormat.usingSample")
                  : t("toolbar.customFormat.usingCell", {
                    label: previewSourceLabel,
                    input: previewBaseCell.input,
                  })}
              </span>
            </div>
            <div
              data-testid="custom-format-preview"
              className="mt-2 truncate text-[18px] font-medium tracking-tight text-gray-900"
              style={{ color: previewDisplay.color ?? undefined }}
            >
              {previewDisplay.text}
            </div>
          </div>
        </div>
        <div className="mt-5 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg border border-gray-300 px-3 py-2 text-[13px] text-gray-700 hover:bg-gray-50"
            onClick={closeModal}
          >
            {t("toolbar.customFormat.cancel")}
          </button>
          <button
            type="submit"
            className="rounded-lg bg-blue-600 px-3 py-2 text-[13px] font-medium text-white hover:bg-blue-700"
          >
            {t("toolbar.customFormat.apply")}
          </button>
        </div>
      </form>
    </div>
  );
}
