import {
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import { RangeSelectIcon } from "./icons";
import type { SpreadsheetCreateTableErrorCode } from "./spreadsheet-ui-session";
import { useCreateTableDialogStoreBridge } from "./use-create-table-dialog-store-bridge";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

interface CreateTableDialogProps {
  onClose: () => void;
}

function errorCodeToMessageKey(code: SpreadsheetCreateTableErrorCode): UiMessageKey {
  switch (code) {
    case "empty":
      return "createTable.empty";
    case "invalidReference":
    case "unknownName":
    case "unknownSheet":
    case "noCurrentRegion":
    case "noUsedCell":
    case "noMatchingCells":
      return "createTable.invalidReference";
    case "invalidTableRange":
      return "createTable.invalidTableRange";
  }

  return "createTable.invalidTableRange";
}

export function CreateTableDialog({ onClose }: CreateTableDialogProps) {
  const { t } = useUiStrings();
  const { createTableFromReference, getInitialRangeLabel } = useCreateTableDialogStoreBridge();
  const dialogId = useId();
  const inputId = useId();
  const headersId = useId();
  const errorId = useId();
  const inputRef = useRef<HTMLInputElement>(null);
  const initialRangeLabel = getInitialRangeLabel();
  const [draft, setDraft] = useState(initialRangeLabel);
  const [hasHeaders, setHasHeaders] = useState(true);
  const [errorCode, setErrorCode] = useState<SpreadsheetCreateTableErrorCode | null>(null);

  useEffect(() => {
    inputRef.current?.focus();
    inputRef.current?.select();
  }, []);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      onClose();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [onClose]);

  const submit = () => {
    const result = createTableFromReference(draft, hasHeaders);
    if (result.ok) {
      onClose();
      return;
    }

    setErrorCode(result.code);
    requestAnimationFrame(() => inputRef.current?.select());
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/25 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onClose();
      }}
    >
      <form
        id={dialogId}
        role="dialog"
        aria-modal="true"
        aria-label={t("createTable.dialogLabel")}
        className="w-full max-w-[372px] overflow-hidden rounded-2xl border border-gray-200 bg-white shadow-[0_22px_58px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          submit();
        }}
      >
        <div className="border-b border-gray-200 px-7 py-4">
          <h2 className="text-[20px] font-semibold leading-none text-gray-800">
            {t("createTable.title")}
          </h2>
        </div>

        <div className="px-7 pb-6 pt-6">
          <label htmlFor={inputId} className="block">
            <span className="mb-2 block text-[19px] leading-6 text-gray-900">
              {t("createTable.rangeQuestion")}
            </span>
            <span
              className={`flex h-[38px] items-center rounded-xl border bg-white pl-3 pr-1.5 ${
                errorCode ? "border-red-400" : "border-green-700/50 focus-within:border-green-700"
              } focus-within:ring-4 focus-within:ring-green-700/25`}
            >
              <input
                id={inputId}
                ref={inputRef}
                type="text"
                data-testid="create-table-range-input"
                className="min-w-0 flex-1 bg-transparent text-[16px] leading-none text-gray-900 outline-none"
                value={draft}
                aria-invalid={errorCode ? "true" : undefined}
                aria-describedby={errorCode ? errorId : undefined}
                onChange={(event) => {
                  setDraft(event.target.value);
                  setErrorCode(null);
                }}
              />
              <button
                type="button"
                className="ml-2 flex h-7 w-7 items-center justify-center rounded-md text-gray-500 hover:bg-gray-100 hover:text-gray-800"
                title={t("createTable.useCurrentSelection")}
                aria-label={t("createTable.useCurrentSelection")}
                onClick={() => {
                  setDraft(getInitialRangeLabel());
                  setErrorCode(null);
                  requestAnimationFrame(() => inputRef.current?.select());
                }}
              >
                <RangeSelectIcon />
              </button>
            </span>
          </label>

          {errorCode ? (
            <p id={errorId} className="mt-2 text-[12px] text-red-600">
              {t(errorCodeToMessageKey(errorCode))}
            </p>
          ) : null}

          <label
            htmlFor={headersId}
            className="mt-3 flex items-center gap-3 text-[18px] leading-none text-gray-900"
          >
            <input
              id={headersId}
              type="checkbox"
              className="h-5 w-5 rounded accent-green-700"
              checked={hasHeaders}
              onChange={(event) => setHasHeaders(event.target.checked)}
            />
            {t("createTable.hasHeaders")}
          </label>

          <div className="mt-7 flex justify-end gap-5">
            <button
              type="button"
              className="h-10 rounded-lg bg-gray-100 px-6 text-[16px] text-gray-900 hover:bg-gray-200"
              onClick={onClose}
            >
              {t("createTable.cancel")}
            </button>
            <button
              type="submit"
              className="h-10 rounded-lg bg-green-700 px-7 text-[16px] font-medium text-white hover:bg-green-800"
            >
              {t("createTable.ok")}
            </button>
          </div>
        </div>
      </form>
    </div>
  );
}
