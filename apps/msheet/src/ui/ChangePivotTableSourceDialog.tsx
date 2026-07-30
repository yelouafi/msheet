import {
  useCallback,
  useEffect,
  useState,
} from "react";
import type {
  SpreadsheetPivotTableCommand,
  SpreadsheetPivotTableCommandErrorCode,
  SpreadsheetPivotTableCommandResult,
  SpreadsheetPivotTableDestinationSheetReadModel,
} from "./spreadsheet-ui-session";
import { useGridFocusReturn } from "./use-grid-focus-return";
import type { MaybePromise } from "./maybe-promise";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

type ChangePivotTableSourceCommand = Extract<
  SpreadsheetPivotTableCommand,
  { kind: "changePivotTableSource" }
>;

interface ChangePivotTableSourceDialogProps {
  command: ChangePivotTableSourceCommand;
  name: string;
  onClose(): void;
  onCommand(
    command: ChangePivotTableSourceCommand,
  ): MaybePromise<SpreadsheetPivotTableCommandResult>;
  sheets: readonly SpreadsheetPivotTableDestinationSheetReadModel[];
}

function errorCodeToMessageKey(
  code: SpreadsheetPivotTableCommandErrorCode,
): UiMessageKey {
  switch (code) {
    case "invalidSource":
      return "pivotTable.error.invalidChangeSource";
    case "changeSourceFailed":
      return "pivotTable.error.changeSourceFailed";
    case "missingPivotTable":
      return "pivotTable.error.missingPivotTable";
    default:
      return "pivotTable.error.changeSourceFailed";
  }
}

export function ChangePivotTableSourceDialog({
  command,
  name,
  onClose,
  onCommand,
  sheets,
}: ChangePivotTableSourceDialogProps) {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const [sheetId, setSheetId] = useState(command.source.sheetId);
  const [range, setRange] = useState(command.source.range);
  const [errorCode, setErrorCode] =
    useState<SpreadsheetPivotTableCommandErrorCode | null>(null);

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    const rangeInput = document.querySelector(
      '[data-testid="change-pivot-table-source-dialog"] [data-testid="pivot-table-source-range"]',
    );
    if (rangeInput instanceof HTMLInputElement) rangeInput.select();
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

  const submit = async () => {
    const result = await onCommand({
      ...command,
      source: {
        kind: "range",
        sheetId,
        range,
      },
    });
    if (result.ok) {
      closeDialog();
      return;
    }
    setErrorCode(result.code);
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
        aria-label={t("pivotTable.changeSourceDialogLabel")}
        data-testid="change-pivot-table-source-dialog"
        className="w-full max-w-[420px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          submit();
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">
          {t("pivotTable.changeSourceTitle")}
        </h2>
        <p className="mt-1 text-[12px] leading-5 text-gray-500">
          {t("pivotTable.changeSourceDescription", { name })}
        </p>

        <fieldset className="mt-4">
          <legend className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
            {t("pivotTable.source")}
          </legend>
          <div className="mt-1.5 grid grid-cols-[minmax(0,1fr)_152px] gap-2">
            <label className="min-w-0">
              <span className="sr-only">
                {t("pivotTable.sourceWorksheet")}
              </span>
              <select
                aria-label={t("pivotTable.sourceWorksheet")}
                data-testid="pivot-table-source-sheet"
                value={sheetId}
                className="h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
                onChange={(event) => {
                  setSheetId(event.currentTarget.value);
                  setErrorCode(null);
                }}
              >
                {sheets.map((sheet) => (
                  <option key={sheet.id} value={sheet.id}>
                    {sheet.name}
                  </option>
                ))}
              </select>
            </label>
            <label>
              <span className="sr-only">{t("pivotTable.sourceRange")}</span>
              <input
                type="text"
                aria-label={t("pivotTable.sourceRange")}
                data-testid="pivot-table-source-range"
                value={range}
                placeholder="A1:C10"
                autoCapitalize="characters"
                spellCheck={false}
                className="h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 font-mono text-[12px] uppercase text-gray-800 outline-none placeholder:text-gray-400 focus:border-green-700"
                onChange={(event) => {
                  setRange(event.currentTarget.value);
                  setErrorCode(null);
                }}
              />
            </label>
          </div>
        </fieldset>

        {errorCode ? (
          <p
            role="alert"
            className="mt-3 rounded-lg bg-red-50 px-3 py-2 text-[12px] text-red-700"
          >
            {t(errorCodeToMessageKey(errorCode))}
          </p>
        ) : null}

        <div className="mt-5 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
            onClick={closeDialog}
          >
            {t("pivotTable.cancel")}
          </button>
          <button
            type="submit"
            data-testid="change-pivot-table-source-submit"
            className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800"
          >
            {t("pivotTable.apply")}
          </button>
        </div>
      </form>
    </div>
  );
}
