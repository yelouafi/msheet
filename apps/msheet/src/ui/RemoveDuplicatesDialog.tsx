import { useCallback, useEffect, useId, useRef, useState } from "react";
import type {
  SpreadsheetRemoveDuplicatesDialogInput,
  SpreadsheetRemoveDuplicatesErrorCode,
} from "./spreadsheet-ui-session";
import {
  getInitialRemoveDuplicatesDialogModel,
  useRemoveDuplicatesDialogModel,
} from "./use-remove-duplicates-dialog-model";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings, type UiMessageKey } from "./ui-i18n";

interface RemoveDuplicatesDialogProps {
  onClose: () => void;
}

function errorCodeToMessageKey(code: SpreadsheetRemoveDuplicatesErrorCode): UiMessageKey {
  switch (code) {
    case "editing":
      return "removeDuplicates.error.editing";
    case "invalidSelection":
      return "removeDuplicates.error.invalidSelection";
    case "sourceTooLarge":
      return "removeDuplicates.error.sourceTooLarge";
    case "noDataRows":
      return "removeDuplicates.error.noDataRows";
    case "noColumns":
      return "removeDuplicates.error.noColumns";
    case "structuredRange":
      return "removeDuplicates.error.structuredRange";
  }
}

export function RemoveDuplicatesDialog({ onClose }: RemoveDuplicatesDialogProps) {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const titleId = useId();
  const firstControlRef = useRef<HTMLInputElement>(null);
  const [initial] = useState(getInitialRemoveDuplicatesDialogModel);
  const [draft, setDraft] = useState<SpreadsheetRemoveDuplicatesDialogInput>(initial.input);
  const [executionError, setExecutionError] = useState<SpreadsheetRemoveDuplicatesErrorCode | null>(
    null,
  );
  const { actions, viewModel } = useRemoveDuplicatesDialogModel(draft);
  const selectedSet = new Set(viewModel.input.columnIndexes);
  const allColumnIndexes = viewModel.columns.map((column) => column.columnIndex);

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    firstControlRef.current?.focus();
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

  const updateSelectedIndexes = (columnIndex: number, checked: boolean) => {
    setExecutionError(null);
    setDraft((current) => ({
      ...current,
      columnIndexes: checked
        ? [...new Set([...current.columnIndexes, columnIndex])].sort((left, right) => left - right)
        : current.columnIndexes.filter((candidate) => candidate !== columnIndex),
    }));
  };

  const submit = () => {
    if (!viewModel.canApply) return;
    const result = actions.dispatchCommand();
    if (result.ok) {
      closeDialog();
      return;
    }
    setExecutionError(result.code ?? "structuredRange");
  };

  const errorCode = executionError ?? viewModel.errorCode;

  return (
    <div
      className="fixed inset-0 z-[80] flex items-center justify-center bg-black/25 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) closeDialog();
      }}
    >
      <form
        data-testid="remove-duplicates-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
        className="w-full max-w-[420px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          submit();
        }}
      >
        <h2 id={titleId} className="text-[18px] font-semibold text-gray-900">
          {t("toolbar.removeDuplicates.title")}
        </h2>
        <p className="mt-1 text-[12px] text-gray-500">
          {t("removeDuplicates.description", { range: viewModel.sourceRangeLabel })}
        </p>

        <label className="mt-4 flex items-center gap-2 text-[13px] text-gray-800">
          <input
            ref={firstControlRef}
            data-testid="remove-duplicates-has-headers"
            type="checkbox"
            className="h-3.5 w-3.5 accent-green-700"
            checked={viewModel.input.hasHeaders}
            disabled={viewModel.hasHeadersLocked}
            onChange={(event) => {
              setExecutionError(null);
              setDraft((current) => ({ ...current, hasHeaders: event.target.checked }));
            }}
          />
          {t("removeDuplicates.hasHeaders")}
        </label>

        <div className="mt-4 mb-2 flex items-center justify-between gap-2">
          <div className="text-[13px] font-semibold text-gray-900">
            {t("toolbar.removeDuplicates.columns")}
          </div>
          <div className="flex gap-1">
            <button
              type="button"
              className="rounded bg-gray-100 px-2 py-1 text-[12px] text-gray-700 hover:bg-gray-200"
              onClick={() => setDraft((current) => ({
                ...current,
                columnIndexes: allColumnIndexes,
              }))}
            >
              {t("toolbar.removeDuplicates.selectAll")}
            </button>
            <button
              type="button"
              className="rounded bg-gray-100 px-2 py-1 text-[12px] text-gray-700 hover:bg-gray-200"
              onClick={() => setDraft((current) => ({ ...current, columnIndexes: [] }))}
            >
              {t("toolbar.removeDuplicates.unselectAll")}
            </button>
          </div>
        </div>

        <div className="max-h-[220px] overflow-auto rounded-md border border-gray-200 p-2">
          <div className="grid gap-1">
            {viewModel.columns.map((column) => {
              const checkboxId = `remove-duplicates-column-${column.columnIndex}`;
              const label = column.name
                ?? t("removeDuplicates.columnFallback", { column: column.columnLabel });
              return (
                <label
                  key={column.columnIndex}
                  htmlFor={checkboxId}
                  className="flex h-7 items-center gap-2 text-[13px] text-gray-900"
                >
                  <input
                    id={checkboxId}
                    type="checkbox"
                    className="h-3.5 w-3.5 accent-green-700"
                    checked={selectedSet.has(column.columnIndex)}
                    onChange={(event) => updateSelectedIndexes(
                      column.columnIndex,
                      event.target.checked,
                    )}
                  />
                  <span className="min-w-0 truncate">{label}</span>
                </label>
              );
            })}
          </div>
        </div>

        {errorCode ? (
          <p role="alert" className="mt-3 text-[12px] text-red-600">
            {t(errorCodeToMessageKey(errorCode))}
          </p>
        ) : null}

        <div className="mt-4 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
            onClick={closeDialog}
          >
            {t("toolbar.removeDuplicates.cancel")}
          </button>
          <button
            type="submit"
            className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800 disabled:cursor-not-allowed disabled:bg-gray-300"
            disabled={!viewModel.canApply}
          >
            {t("toolbar.removeDuplicates.ok")}
          </button>
        </div>
      </form>
    </div>
  );
}
