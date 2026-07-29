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
  SpreadsheetPivotTableRankFilterReadModel,
} from "./spreadsheet-ui-session";
import { useGridFocusReturn } from "./use-grid-focus-return";
import { useUiStrings } from "./ui-i18n";

type ApplyRankFilterCommand = Extract<
  SpreadsheetPivotTableFieldCommand,
  { kind: "setPivotTableFieldRankFilter" }
>;
type ClearRankFilterCommand = Extract<
  SpreadsheetPivotTableFieldCommand,
  { kind: "clearPivotTableFieldRankFilter" }
>;

interface PivotTableRankFilterDialogProps {
  fieldLabel: string;
  initialDirection?: SpreadsheetPivotTableRankFilterReadModel["direction"];
  rankFilter: SpreadsheetPivotTableRankFilterReadModel;
  onClose(): void;
  onCommand(
    command: ApplyRankFilterCommand | ClearRankFilterCommand,
  ): SpreadsheetPivotTableFieldCommandResult;
}

export function PivotTableRankFilterDialog({
  fieldLabel,
  initialDirection,
  rankFilter,
  onClose,
  onCommand,
}: PivotTableRankFilterDialogProps) {
  const { t } = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  const countRef = useRef<HTMLInputElement>(null);
  const [direction, setDirection] = useState(
    initialDirection ?? rankFilter.direction,
  );
  const [count, setCount] = useState(String(rankFilter.count));
  const [measureId, setMeasureId] = useState(rankFilter.measureId);
  const [errorCode, setErrorCode] =
    useState<SpreadsheetPivotTableFieldCommandErrorCode | null>(null);

  const closeDialog = useCallback(() => {
    onClose();
    returnFocusToGrid();
  }, [onClose, returnFocusToGrid]);

  useEffect(() => {
    countRef.current?.focus();
    countRef.current?.select();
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
      ...rankFilter.applyCommand,
      direction,
      count,
      measureId,
    });
    if (result.ok) {
      closeDialog();
      return;
    }
    setErrorCode(result.code);
  };

  const clear = () => {
    const result = onCommand(rankFilter.clearCommand);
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
        aria-label={t("pivotTable.rankFilterTitle", { label: fieldLabel })}
        data-testid="pivot-table-rank-filter-dialog"
        className="w-full max-w-[460px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          apply();
        }}
      >
        <h2 className="text-[18px] font-semibold text-gray-900">
          {t("pivotTable.rankFilterTitle", { label: fieldLabel })}
        </h2>
        <p className="mt-1 text-[12px] leading-5 text-gray-500">
          {t("pivotTable.rankFilterDescription")}
        </p>

        <fieldset className="mt-4">
          <legend className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
            {t("pivotTable.rankFilterShow")}
          </legend>
          <div className="mt-1.5 grid grid-cols-[1fr_88px_88px] gap-2">
            <select
              aria-label={t("pivotTable.rankFilterDirection")}
              data-testid="pivot-table-rank-filter-direction"
              value={direction}
              className="h-9 rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
              onChange={(event) => {
                setDirection(event.currentTarget.value as "top" | "bottom");
                setErrorCode(null);
              }}
            >
              <option value="top">{t("pivotTable.rankFilter.top")}</option>
              <option value="bottom">{t("pivotTable.rankFilter.bottom")}</option>
            </select>
            <input
              ref={countRef}
              type="number"
              min={1}
              max={1000}
              step={1}
              inputMode="numeric"
              aria-label={t("pivotTable.rankFilterCount")}
              data-testid="pivot-table-rank-filter-count"
              value={count}
              className="h-9 rounded-lg border border-gray-200 bg-white px-2.5 text-right text-[12px] text-gray-800 outline-none focus:border-green-700"
              onChange={(event) => {
                setCount(event.currentTarget.value);
                setErrorCode(null);
              }}
            />
            <div className="flex h-9 items-center rounded-lg border border-gray-200 bg-gray-50 px-2.5 text-[12px] text-gray-600">
              {t("pivotTable.rankFilterItems")}
            </div>
          </div>
        </fieldset>

        <label className="mt-3 block">
          <span className="text-[11px] font-semibold uppercase tracking-wide text-gray-500">
            {t("pivotTable.rankFilterBy")}
          </span>
          <select
            aria-label={t("pivotTable.rankFilterMeasure")}
            data-testid="pivot-table-rank-filter-measure"
            value={measureId}
            className="mt-1.5 h-9 w-full rounded-lg border border-gray-200 bg-white px-2.5 text-[12px] text-gray-800 outline-none focus:border-green-700"
            onChange={(event) => {
              setMeasureId(event.currentTarget.value);
              setErrorCode(null);
            }}
          >
            {rankFilter.measures.map((measure) => (
              <option key={measure.id} value={measure.id}>
                {measure.label}
              </option>
            ))}
          </select>
        </label>

        {errorCode ? (
          <p
            role="alert"
            className="mt-3 rounded-lg bg-red-50 px-3 py-2 text-[12px] text-red-700"
          >
            {t(
              errorCode === "invalidRankFilter"
                ? "pivotTable.error.invalidRankFilter"
                : "pivotTable.error.fieldUpdateFailed",
            )}
          </p>
        ) : null}

        <div className="mt-5 flex items-center justify-between gap-2">
          <button
            type="button"
            disabled={!rankFilter.isActive}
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
              disabled={count.trim().length === 0 || measureId.length === 0}
              data-testid="pivot-table-rank-filter-apply"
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
