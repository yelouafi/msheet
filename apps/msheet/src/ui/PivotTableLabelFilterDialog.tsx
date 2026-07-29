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
  SpreadsheetPivotTableLabelFilterReadModel,
} from "./spreadsheet-ui-session";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings } from "./ui-i18n";

type LabelFilterOperator =
  SpreadsheetPivotTableLabelFilterReadModel["operator"];
type ApplyLabelFilterCommand = Extract<
  SpreadsheetPivotTableFieldCommand,
  { kind: "setPivotTableFieldLabelFilter" }
>;
type ClearLabelFilterCommand = Extract<
  SpreadsheetPivotTableFieldCommand,
  { kind: "clearPivotTableFieldLabelFilter" }
>;

const LABEL_FILTER_OPERATORS: readonly LabelFilterOperator[] = [
  "equals",
  "notEquals",
  "beginsWith",
  "endsWith",
  "contains",
  "doesNotContain",
];

interface PivotTableLabelFilterDialogProps {
  fieldLabel: string;
  initialOperator?: LabelFilterOperator;
  labelFilter: SpreadsheetPivotTableLabelFilterReadModel;
  onClose(): void;
  onCommand(
    command: ApplyLabelFilterCommand | ClearLabelFilterCommand,
  ): SpreadsheetPivotTableFieldCommandResult;
}

export function PivotTableLabelFilterDialog({
  fieldLabel,
  initialOperator,
  labelFilter,
  onClose,
  onCommand,
}: PivotTableLabelFilterDialogProps) {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const inputRef = useRef<HTMLInputElement>(null);
  const [operator, setOperator] =
    useState<LabelFilterOperator>(
      initialOperator ?? labelFilter.operator,
    );
  const [value, setValue] = useState(labelFilter.value);
  const [errorCode, setErrorCode] =
    useState<SpreadsheetPivotTableFieldCommandErrorCode | null>(null);

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    inputRef.current?.focus();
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

  const apply = () => {
    const result = onCommand({
      ...labelFilter.applyCommand,
      operator,
      value,
    });
    if (result.ok) {
      closeDialog();
      return;
    }
    setErrorCode(result.code);
  };

  const clear = () => {
    const result = onCommand(labelFilter.clearCommand);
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
        aria-label={t("pivotTable.labelFilterTitle", { label: fieldLabel })}
        data-testid="pivot-table-label-filter-dialog"
        className="w-full max-w-[420px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          apply();
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">
          {t("pivotTable.labelFilterTitle", { label: fieldLabel })}
        </h2>
        <p className="mt-1 text-[12px] leading-5 text-gray-500">
          {t("pivotTable.labelFilterDescription")}
        </p>

        <label className="mt-4 block">
          <span className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
            {t("pivotTable.labelFilterOperator")}
          </span>
          <select
            aria-label={t("pivotTable.labelFilterOperator")}
            data-testid="pivot-table-label-filter-operator"
            value={operator}
            className="mt-1.5 h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
            onChange={(event) => {
              setOperator(event.currentTarget.value as LabelFilterOperator);
              setErrorCode(null);
            }}
          >
            {LABEL_FILTER_OPERATORS.map((nextOperator) => (
              <option key={nextOperator} value={nextOperator}>
                {t(`pivotTable.labelFilter.${nextOperator}`)}
              </option>
            ))}
          </select>
        </label>

        <label className="mt-3 block">
          <span className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
            {t("pivotTable.labelFilterValue")}
          </span>
          <input
            ref={inputRef}
            type="text"
            aria-label={t("pivotTable.labelFilterValue")}
            data-testid="pivot-table-label-filter-value"
            value={value}
            maxLength={255}
            className="mt-1.5 h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
            onChange={(event) => {
              setValue(event.currentTarget.value);
              setErrorCode(null);
            }}
          />
        </label>

        {errorCode ? (
          <p
            role="alert"
            className="mt-3 rounded-lg bg-red-50 px-3 py-2 text-[12px] text-red-700"
          >
            {t(
              errorCode === "invalidLabelFilter"
                ? "pivotTable.error.invalidLabelFilter"
                : "pivotTable.error.fieldUpdateFailed",
            )}
          </p>
        ) : null}

        <div className="mt-5 flex items-center justify-between gap-2">
          <button
            type="button"
            disabled={!labelFilter.isActive}
            className="rounded-lg px-3 py-2 text-[13px] text-red-700 hover:bg-red-50 disabled:cursor-default disabled:text-gray-300 disabled:hover:bg-transparent"
            onClick={clear}
          >
            {t("pivotTable.filterClear")}
          </button>
          <div className="flex gap-2">
            <button
              type="button"
              className="rounded-lg bg-gray-100 px-4 py-2 text-[13px] text-gray-800 hover:bg-gray-200"
              onClick={closeDialog}
            >
              {t("pivotTable.filterCancel")}
            </button>
            <button
              type="submit"
              disabled={value.trim().length === 0}
              data-testid="pivot-table-label-filter-apply"
              className="rounded-lg bg-green-700 px-5 py-2 text-[13px] font-medium text-white hover:bg-green-800 disabled:cursor-default disabled:bg-gray-300"
            >
              {t("pivotTable.filterApply")}
            </button>
          </div>
        </div>
      </form>
    </div>
  );
}
