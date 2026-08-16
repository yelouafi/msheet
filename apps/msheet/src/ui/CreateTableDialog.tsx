import {
  useCallback,
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import { ReferenceSelector } from "./ReferenceSelector";
import type { SpreadsheetCreateTableErrorCode } from "./spreadsheet-ui-session";
import { useCreateTableDialogModel } from "./use-create-table-dialog-model";
import { useGridFocusReturn } from "./use-grid-focus-return";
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
  const {
    actions,
    viewModel,
  } = useCreateTableDialogModel();
  const {
    dispatchCommand,
  } = actions;
  const {
    initialRangeLabel,
  } = viewModel;
  const returnFocusToGrid = useGridFocusReturn();
  const dialogId = useId();
  const inputId = useId();
  const headersId = useId();
  const errorId = useId();
  const inputRef = useRef<HTMLInputElement>(null);
  const [draft, setDraft] = useState(initialRangeLabel);
  const [hasHeaders, setHasHeaders] = useState(true);
  const [errorCode, setErrorCode] = useState<SpreadsheetCreateTableErrorCode | null>(null);

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    inputRef.current?.focus();
    inputRef.current?.select();
  }, []);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      closeDialog();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [closeDialog]);

  const submit = () => {
    const result = dispatchCommand({
      kind: "createTableFromReference",
      reference: draft,
      hasHeaders,
    });
    if (result.ok) {
      closeDialog();
      return;
    }

    setErrorCode(result.code);
    requestAnimationFrame(() => inputRef.current?.select());
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/25 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) closeDialog();
      }}
    >
      <form
        id={dialogId}
        role="dialog"
        aria-modal="true"
        aria-label={t("createTable.dialogLabel")}
        className="w-full max-w-[380px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          submit();
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">{t("createTable.title")}</h2>

        <div className="mt-4 space-y-3">
          <ReferenceSelector
            ref={inputRef}
            ariaDescribedBy={errorCode ? errorId : undefined}
            doneLabel={t("createTable.useCurrentSelection")}
            id={inputId}
            inputTestId="create-table-range-input"
            invalid={Boolean(errorCode)}
            label={t("createTable.rangeQuestion")}
            pickLabel={t("createTable.useCurrentSelection")}
            picking={false}
            size="lg"
            tone="green"
            value={draft}
            onPick={() => {
              setDraft(initialRangeLabel);
              setErrorCode(null);
              requestAnimationFrame(() => inputRef.current?.select());
            }}
            onValueChange={(value) => {
              setDraft(value);
              setErrorCode(null);
            }}
          />

          {errorCode ? (
            <p id={errorId} className="text-[12px] text-red-600">
              {t(errorCodeToMessageKey(errorCode))}
            </p>
          ) : null}

          <label
            htmlFor={headersId}
            className="flex items-center gap-2.5 text-[14px] leading-5 text-gray-900"
          >
            <input
              id={headersId}
              type="checkbox"
              className="h-4 w-4 rounded accent-green-700"
              checked={hasHeaders}
              onChange={(event) => setHasHeaders(event.target.checked)}
            />
            {t("createTable.hasHeaders")}
          </label>
        </div>

        <div className="mt-5 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
            onClick={closeDialog}
          >
            {t("createTable.cancel")}
          </button>
          <button
            type="submit"
            className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800"
          >
            {t("createTable.ok")}
          </button>
        </div>
      </form>
    </div>
  );
}
