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
  SpreadsheetPivotTableValueFilterReadModel,
} from "./spreadsheet-ui-session";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings } from "./ui-i18n";

type ValueFilterOperator =
  SpreadsheetPivotTableValueFilterReadModel["operator"];
type ApplyValueFilterCommand = Extract<
  SpreadsheetPivotTableFieldCommand,
  { kind: "setPivotTableFieldValueFilter" }
>;
type ClearValueFilterCommand = Extract<
  SpreadsheetPivotTableFieldCommand,
  { kind: "clearPivotTableFieldValueFilter" }
>;

const VALUE_FILTER_OPERATORS: readonly ValueFilterOperator[] = [
  "equals",
  "notEquals",
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual",
  "between",
  "notBetween",
];

interface PivotTableValueFilterDialogProps {
  fieldLabel: string;
  initialOperator?: ValueFilterOperator;
  valueFilter: SpreadsheetPivotTableValueFilterReadModel;
  onClose(): void;
  onCommand(
    command: ApplyValueFilterCommand | ClearValueFilterCommand,
  ): SpreadsheetPivotTableFieldCommandResult;
}

export function PivotTableValueFilterDialog({
  fieldLabel,
  initialOperator,
  valueFilter,
  onClose,
  onCommand,
}: PivotTableValueFilterDialogProps) {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const valueRef = useRef<HTMLInputElement>(null);
  const [measureId, setMeasureId] = useState(valueFilter.measureId);
  const [operator, setOperator] =
    useState<ValueFilterOperator>(
      initialOperator ?? valueFilter.operator,
    );
  const [value, setValue] = useState(valueFilter.value);
  const [secondValue, setSecondValue] = useState(valueFilter.secondValue);
  const [errorCode, setErrorCode] =
    useState<SpreadsheetPivotTableFieldCommandErrorCode | null>(null);

  const usesSecondValue = operator === "between" || operator === "notBetween";

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    valueRef.current?.focus();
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
      ...valueFilter.applyCommand,
      measureId,
      operator,
      value,
      ...(usesSecondValue ? { secondValue } : {}),
    });
    if (result.ok) {
      closeDialog();
      return;
    }
    setErrorCode(result.code);
  };

  const clear = () => {
    const result = onCommand(valueFilter.clearCommand);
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
        aria-label={t("pivotTable.valueFilterTitle", { label: fieldLabel })}
        data-testid="pivot-table-value-filter-dialog"
        className="w-full max-w-[440px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          apply();
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">
          {t("pivotTable.valueFilterTitle", { label: fieldLabel })}
        </h2>
        <p className="mt-1 text-[12px] leading-5 text-gray-500">
          {t("pivotTable.valueFilterDescription")}
        </p>

        <label className="mt-4 block">
          <span className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
            {t("pivotTable.valueFilterMeasure")}
          </span>
          <select
            aria-label={t("pivotTable.valueFilterMeasure")}
            data-testid="pivot-table-value-filter-measure"
            value={measureId}
            className="mt-1.5 h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
            onChange={(event) => {
              setMeasureId(event.currentTarget.value);
              setErrorCode(null);
            }}
          >
            {valueFilter.measures.map((measure) => (
              <option key={measure.id} value={measure.id}>
                {measure.label}
              </option>
            ))}
          </select>
        </label>

        <label className="mt-3 block">
          <span className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
            {t("pivotTable.valueFilterOperator")}
          </span>
          <select
            aria-label={t("pivotTable.valueFilterOperator")}
            data-testid="pivot-table-value-filter-operator"
            value={operator}
            className="mt-1.5 h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
            onChange={(event) => {
              setOperator(event.currentTarget.value as ValueFilterOperator);
              setErrorCode(null);
            }}
          >
            {VALUE_FILTER_OPERATORS.map((nextOperator) => (
              <option key={nextOperator} value={nextOperator}>
                {t(`pivotTable.valueFilter.${nextOperator}`)}
              </option>
            ))}
          </select>
        </label>

        <div className={`mt-3 grid gap-3 ${
          usesSecondValue ? "grid-cols-2" : "grid-cols-1"
        }`}>
          <label className="block">
            <span className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
              {usesSecondValue
                ? t("pivotTable.valueFilterMinimum")
                : t("pivotTable.valueFilterValue")}
            </span>
            <input
              ref={valueRef}
              type="text"
              inputMode="decimal"
              aria-label={usesSecondValue
                ? t("pivotTable.valueFilterMinimum")
                : t("pivotTable.valueFilterValue")}
              data-testid="pivot-table-value-filter-value"
              value={value}
              maxLength={255}
              className="mt-1.5 h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
              onChange={(event) => {
                setValue(event.currentTarget.value);
                setErrorCode(null);
              }}
            />
          </label>

          {usesSecondValue ? (
            <label className="block">
              <span className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
                {t("pivotTable.valueFilterMaximum")}
              </span>
              <input
                type="text"
                inputMode="decimal"
                aria-label={t("pivotTable.valueFilterMaximum")}
                data-testid="pivot-table-value-filter-second-value"
                value={secondValue}
                maxLength={255}
                className="mt-1.5 h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
                onChange={(event) => {
                  setSecondValue(event.currentTarget.value);
                  setErrorCode(null);
                }}
              />
            </label>
          ) : null}
        </div>

        {errorCode ? (
          <p
            role="alert"
            className="mt-3 rounded-lg bg-red-50 px-3 py-2 text-[12px] text-red-700"
          >
            {t(
              errorCode === "invalidValueFilter"
                ? "pivotTable.error.invalidValueFilter"
                : "pivotTable.error.fieldUpdateFailed",
            )}
          </p>
        ) : null}

        <div className="mt-5 flex items-center justify-between gap-2">
          <button
            type="button"
            disabled={!valueFilter.isActive}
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
              disabled={
                measureId.length === 0
                || value.trim().length === 0
                || (usesSecondValue && secondValue.trim().length === 0)
              }
              data-testid="pivot-table-value-filter-apply"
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
