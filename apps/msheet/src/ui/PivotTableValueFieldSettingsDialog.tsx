import {
  useCallback,
  useEffect,
  useRef,
  useState,
} from "react";
import type {
  SpreadsheetPivotTableFieldCommand,
  SpreadsheetPivotTableFieldCommandErrorCode,
  SpreadsheetPivotTableFieldCommandResult,
} from "./spreadsheet-ui-session";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

type SetMeasureCaptionCommand = Extract<
  SpreadsheetPivotTableFieldCommand,
  { kind: "setPivotTableMeasureCaption" }
>;

interface PivotTableValueFieldSettingsDialogProps {
  command: SetMeasureCaptionCommand;
  onClose(): void;
  onCommand(
    command: SetMeasureCaptionCommand,
  ): SpreadsheetPivotTableFieldCommandResult;
}

function errorCodeToMessageKey(
  code: SpreadsheetPivotTableFieldCommandErrorCode,
): UiMessageKey {
  return code === "invalidCaption"
    ? "pivotTable.error.invalidCaption"
    : "pivotTable.error.fieldUpdateFailed";
}

export function PivotTableValueFieldSettingsDialog({
  command,
  onClose,
  onCommand,
}: PivotTableValueFieldSettingsDialogProps) {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const captionInputRef = useRef<HTMLInputElement>(null);
  const [caption, setCaption] = useState(command.caption);
  const [errorCode, setErrorCode] =
    useState<SpreadsheetPivotTableFieldCommandErrorCode | null>(null);

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    captionInputRef.current?.select();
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
    const result = onCommand({
      ...command,
      caption,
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
        aria-label={t("pivotTable.valueFieldSettings")}
        data-testid="pivot-table-value-field-settings-dialog"
        className="w-full max-w-[400px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          submit();
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">
          {t("pivotTable.valueFieldSettings")}
        </h2>
        <p className="mt-1 text-[12px] leading-5 text-gray-500">
          {t("pivotTable.valueFieldSettingsDescription")}
        </p>

        <label className="mt-4 block">
          <span className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
            {t("pivotTable.customName")}
          </span>
          <input
            ref={captionInputRef}
            type="text"
            aria-label={t("pivotTable.customName")}
            data-testid="pivot-table-measure-caption-input"
            value={caption}
            maxLength={255}
            className="mt-1.5 h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
            onChange={(event) => {
              setCaption(event.currentTarget.value);
              setErrorCode(null);
            }}
          />
        </label>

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
            data-testid="pivot-table-measure-caption-submit"
            className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800"
          >
            {t("pivotTable.save")}
          </button>
        </div>
      </form>
    </div>
  );
}
