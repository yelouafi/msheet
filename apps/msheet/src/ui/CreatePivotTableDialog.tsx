import {
  useCallback,
  useEffect,
  useRef,
  useState,
} from "react";
import type {
  SpreadsheetPivotTableInsertErrorCode,
} from "./spreadsheet-ui-session";
import {
  PivotTableDestinationFields,
  type PivotTableDestinationMode,
} from "./PivotTableDestinationFields";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { usePivotTableInsertModel } from "./use-pivot-table-model";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

interface CreatePivotTableDialogProps {
  onClose: () => void;
}

function errorCodeToMessageKey(
  code: SpreadsheetPivotTableInsertErrorCode,
): UiMessageKey {
  switch (code) {
    case "editing":
      return "pivotTable.error.editing";
    case "invalidSelection":
      return "pivotTable.error.invalidSelection";
    case "emptySource":
      return "pivotTable.error.emptySource";
    case "invalidSource":
      return "pivotTable.error.invalidSource";
    case "invalidDestination":
      return "pivotTable.error.invalidDestination";
    case "creationFailed":
      return "pivotTable.error.creationFailed";
  }
}

export function CreatePivotTableDialog({
  onClose,
}: CreatePivotTableDialogProps) {
  const { t } = useUiStrings();
  const { actions, viewModel } = usePivotTableInsertModel();
  const returnFocusToGrid = useGridFocusReturn();
  const createButtonRef = useRef<HTMLButtonElement>(null);
  const [errorCode, setErrorCode] =
    useState<SpreadsheetPivotTableInsertErrorCode | null>(
      viewModel.errorCode ?? null,
    );
  const [destinationMode, setDestinationMode] =
    useState<PivotTableDestinationMode>(viewModel.destination.kind);
  const [destinationSheetId, setDestinationSheetId] = useState(
    viewModel.destination.kind === "existingSheet"
      ? viewModel.destination.sheetId
      : viewModel.destinationSheets[0]?.id ?? "",
  );
  const [destinationAnchor, setDestinationAnchor] = useState(
    viewModel.destination.kind === "existingSheet"
      ? viewModel.destination.anchor
      : "A1",
  );

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    createButtonRef.current?.focus();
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
    const result = actions.dispatchCreateCommand({
      kind: "createPivotTableFromSelection",
      destination: destinationMode === "newSheet"
        ? { kind: "newSheet" }
        : {
            kind: "existingSheet",
            sheetId: destinationSheetId,
            anchor: destinationAnchor,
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
        aria-label={t("pivotTable.dialogLabel")}
        className="w-full max-w-[460px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          submit();
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">
          {t("pivotTable.title")}
        </h2>
        <p className="mt-1 text-[12px] leading-5 text-gray-500">
          {t("pivotTable.description")}
        </p>

        <div className="mt-4 space-y-4">
          <section>
            <h3 className="text-[12px] font-semibold uppercase tracking-wide text-gray-500">
              {t("pivotTable.source")}
            </h3>
            <div
              data-testid="pivot-table-source"
              className="mt-1.5 rounded-lg border border-gray-200 bg-gray-50 px-3 py-2 text-[13px] text-gray-800"
            >
              {viewModel.source?.label ?? t("pivotTable.sourceUnavailable")}
            </div>
          </section>

          <section>
            <h3 className="text-[12px] font-semibold uppercase tracking-wide text-gray-500">
              {t("pivotTable.fields")}
            </h3>
            <div className="mt-1.5 max-h-[180px] overflow-y-auto rounded-lg border border-gray-200">
              {viewModel.fields.length > 0 ? (
                viewModel.fields.map((field) => (
                  <div
                    key={field.id}
                    className="flex items-center justify-between gap-3 border-b border-gray-100 px-3 py-2 last:border-b-0"
                  >
                    <span className="min-w-0 truncate text-[13px] text-gray-800">
                      {field.name}
                    </span>
                    <span className="flex shrink-0 gap-1">
                      {field.defaultAreas.map((area) => (
                        <span
                          key={area}
                          className="rounded-full bg-green-50 px-2 py-0.5 text-[10px] font-medium text-green-800"
                        >
                          {t(`pivotTable.area.${area}`)}
                        </span>
                      ))}
                    </span>
                  </div>
                ))
              ) : (
                <p className="px-3 py-3 text-[12px] text-gray-500">
                  {t("pivotTable.noFields")}
                </p>
              )}
            </div>
          </section>

          <PivotTableDestinationFields
            allowNewSheet
            anchor={destinationAnchor}
            mode={destinationMode}
            sheetId={destinationSheetId}
            sheets={viewModel.destinationSheets}
            onAnchorChange={(anchor) => {
              setDestinationAnchor(anchor);
              setErrorCode(null);
            }}
            onModeChange={(mode) => {
              setDestinationMode(mode);
              setErrorCode(null);
            }}
            onSheetIdChange={(sheetId) => {
              setDestinationSheetId(sheetId);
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
            ref={createButtonRef}
            type="submit"
            data-testid="create-pivot-table-submit"
            disabled={!viewModel.canCreate}
            className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800 disabled:cursor-not-allowed disabled:bg-gray-300"
          >
            {t("pivotTable.create")}
          </button>
        </div>
      </form>
    </div>
  );
}
