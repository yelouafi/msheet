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
import { PivotTableDestinationFields } from "./PivotTableDestinationFields";
import type { MaybePromise } from "./maybe-promise";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

type DuplicatePivotTableCommand = Extract<
  SpreadsheetPivotTableCommand,
  { kind: "duplicatePivotTable" }
>;

interface DuplicatePivotTableDialogProps {
  command: DuplicatePivotTableCommand;
  name: string;
  onClose(): void;
  onCommand(
    command: DuplicatePivotTableCommand,
  ): MaybePromise<SpreadsheetPivotTableCommandResult>;
  sheets: readonly SpreadsheetPivotTableDestinationSheetReadModel[];
}

function errorCodeToMessageKey(
  code: SpreadsheetPivotTableCommandErrorCode,
): UiMessageKey {
  switch (code) {
    case "invalidDestination":
      return "pivotTable.error.invalidDestination";
    case "duplicateFailed":
      return "pivotTable.error.duplicateFailed";
    case "missingPivotTable":
      return "pivotTable.error.missingPivotTable";
    default:
      return "pivotTable.error.duplicateFailed";
  }
}

export function DuplicatePivotTableDialog({
  command,
  name,
  onClose,
  onCommand,
  sheets,
}: DuplicatePivotTableDialogProps) {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const [sheetId, setSheetId] = useState(command.destination.sheetId);
  const [anchor, setAnchor] = useState(command.destination.anchor);
  const [errorCode, setErrorCode] =
    useState<SpreadsheetPivotTableCommandErrorCode | null>(null);

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    const locationInput = document.querySelector(
      '[data-testid="duplicate-pivot-table-dialog"] [data-testid="pivot-table-destination-anchor"]',
    );
    if (locationInput instanceof HTMLInputElement) locationInput.select();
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
      destination: {
        kind: "existingSheet",
        sheetId,
        anchor,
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
        aria-label={t("pivotTable.duplicateDialogLabel")}
        data-testid="duplicate-pivot-table-dialog"
        className="w-full max-w-[420px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          submit();
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">
          {t("pivotTable.duplicateTitle")}
        </h2>
        <p className="mt-1 text-[12px] leading-5 text-gray-500">
          {t("pivotTable.duplicateDescription", { name })}
        </p>

        <div className="mt-4">
          <PivotTableDestinationFields
            allowNewSheet={false}
            anchor={anchor}
            mode="existingSheet"
            sheetId={sheetId}
            sheets={sheets}
            onAnchorChange={(nextAnchor) => {
              setAnchor(nextAnchor);
              setErrorCode(null);
            }}
            onSheetIdChange={(nextSheetId) => {
              setSheetId(nextSheetId);
              setErrorCode(null);
            }}
          />
        </div>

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
            data-testid="duplicate-pivot-table-submit"
            className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800"
          >
            {t("pivotTable.duplicate")}
          </button>
        </div>
      </form>
    </div>
  );
}
