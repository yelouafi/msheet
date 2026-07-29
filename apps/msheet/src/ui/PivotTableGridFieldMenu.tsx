import {
  useEffect,
  useRef,
  useState,
} from "react";
import { createPortal } from "react-dom";
import type {
  SpreadsheetPivotTableAxisFieldReadModel,
  SpreadsheetPivotTableFieldCommand,
  SpreadsheetPivotTableFieldCommandErrorCode,
  SpreadsheetPivotTableFieldCommandResult,
  SpreadsheetPivotTableSortCommandOption,
} from "./spreadsheet-ui-session";
import { getPivotTableCommandErrorMessage } from "./pivot-table-error-message";
import { useUiStrings } from "./ui-i18n";

interface PivotTableGridFieldMenuProps {
  anchorRect: DOMRect;
  axisField: SpreadsheetPivotTableAxisFieldReadModel;
  fieldLabel: string;
  onClose(): void;
  onCommand(
    command: SpreadsheetPivotTableFieldCommand,
  ): SpreadsheetPivotTableFieldCommandResult;
  onOpenLabelFilter(): void;
  onOpenRankFilter(): void;
  onOpenValueFilter(): void;
}

export function PivotTableGridFieldMenu({
  anchorRect,
  axisField,
  fieldLabel,
  onClose,
  onCommand,
  onOpenLabelFilter,
  onOpenRankFilter,
  onOpenValueFilter,
}: PivotTableGridFieldMenuProps) {
  const { t } = useUiStrings();
  const selectRef = useRef<HTMLSelectElement>(null);
  const [errorCode, setErrorCode] =
    useState<SpreadsheetPivotTableFieldCommandErrorCode | null>(null);

  useEffect(() => {
    selectRef.current?.focus();
  }, []);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      event.preventDefault();
      onClose();
    };
    window.addEventListener("keydown", handleKeyDown);
    return () => window.removeEventListener("keydown", handleKeyDown);
  }, [onClose]);

  const runCommand = (command: SpreadsheetPivotTableFieldCommand) => {
    const result = onCommand(command);
    if (result.ok) {
      onClose();
      return;
    }
    setErrorCode(result.code);
  };

  const menuWidth = 286;
  const menuHeight = axisField.isFiltered ? 418 : 374;
  const left = Math.max(
    8,
    Math.min(anchorRect.right - menuWidth, window.innerWidth - menuWidth - 8),
  );
  const belowTop = anchorRect.bottom + 4;
  const top = belowTop + menuHeight <= window.innerHeight - 8
    ? belowTop
    : Math.max(8, anchorRect.top - menuHeight - 4);

  return createPortal(
    <div
      className="fixed inset-0 z-50"
      onPointerDown={onClose}
    >
      <div
        id="pivot-table-grid-field-menu"
        role="dialog"
        aria-label={t("pivotTable.gridFieldMenuTitle", {
          label: fieldLabel,
        })}
        data-testid="pivot-table-grid-field-menu"
        style={{ left, top, width: menuWidth }}
        className="fixed overflow-hidden rounded-lg border border-gray-200 bg-white shadow-xl"
        onKeyDown={(event) => event.stopPropagation()}
        onPointerDown={(event) => event.stopPropagation()}
      >
        <div className="border-b border-gray-200 px-3 py-2.5">
          <h3 className="truncate text-[13px] font-semibold text-gray-900">
            {fieldLabel}
          </h3>
        </div>

        <div className="space-y-3 p-3">
          <label className="block">
            <span className="text-[10px] font-semibold uppercase tracking-wide text-gray-500">
              {t("pivotTable.sortBy")}
            </span>
            <select
              ref={selectRef}
              aria-label={t("pivotTable.sortField", { label: fieldLabel })}
              data-testid="pivot-table-grid-field-sort"
              value={axisField.sortOptionId}
              className="mt-1.5 h-8 w-full rounded-md border border-gray-200 bg-white px-2 text-[12px] text-gray-800 outline-none focus:border-green-700"
              onChange={(event) => {
                const option = axisField.sortOptions.find(
                  (candidate) => candidate.id === event.currentTarget.value,
                );
                if (!option) return;
                setErrorCode(null);
                runCommand(option.command);
              }}
            >
              {axisField.sortOptions.map((option) => (
                <option key={option.id} value={option.id}>
                  {getSortOptionLabel(option, t)}
                </option>
              ))}
            </select>
          </label>

          <div className="border-t border-gray-100 pt-2">
            <button
              type="button"
              data-testid="pivot-table-grid-label-filter"
              className="flex w-full items-center justify-between rounded-md px-2 py-2 text-left text-[12px] text-gray-800 hover:bg-gray-50 focus:outline-none focus:ring-2 focus:ring-green-600/30"
              onClick={() => {
                onOpenLabelFilter();
                onClose();
              }}
            >
              <span>{t("pivotTable.labelFilters")}</span>
              {axisField.labelFilter.isActive ? (
                <span
                  aria-hidden="true"
                  className="h-2 w-2 rounded-full bg-green-700"
                />
              ) : null}
            </button>

            {axisField.labelFilter.isActive ? (
              <p
                className="truncate px-2 pb-1 text-[10px] text-gray-500"
                title={`${t(
                  `pivotTable.labelFilter.${axisField.labelFilter.operator}`,
                )}: ${axisField.labelFilter.value}`}
              >
                {t(
                  `pivotTable.labelFilter.${axisField.labelFilter.operator}`,
                )}: {axisField.labelFilter.value}
              </p>
            ) : null}

            <button
              type="button"
              data-testid="pivot-table-grid-value-filter"
              className="flex w-full items-center justify-between rounded-md px-2 py-2 text-left text-[12px] text-gray-800 hover:bg-gray-50 focus:outline-none focus:ring-2 focus:ring-green-600/30"
              onClick={() => {
                onOpenValueFilter();
                onClose();
              }}
            >
              <span>{t("pivotTable.valueFilters")}</span>
              {axisField.valueFilter.isActive ? (
                <span
                  aria-hidden="true"
                  className="h-2 w-2 rounded-full bg-green-700"
                />
              ) : null}
            </button>

            {axisField.valueFilter.isActive ? (
              <p
                className="truncate px-2 pb-1 text-[10px] text-gray-500"
                title={getValueFilterSummary(axisField, t)}
              >
                {getValueFilterSummary(axisField, t)}
              </p>
            ) : null}

            <button
              type="button"
              data-testid="pivot-table-grid-rank-filter"
              className="flex w-full items-center justify-between rounded-md px-2 py-2 text-left text-[12px] text-gray-800 hover:bg-gray-50 focus:outline-none focus:ring-2 focus:ring-green-600/30"
              onClick={() => {
                onOpenRankFilter();
                onClose();
              }}
            >
              <span>{t("pivotTable.top10Filter")}</span>
              {axisField.rankFilter.isActive ? (
                <span
                  aria-hidden="true"
                  className="h-2 w-2 rounded-full bg-green-700"
                />
              ) : null}
            </button>

            {axisField.rankFilter.isActive ? (
              <p
                className="truncate px-2 pb-1 text-[10px] text-gray-500"
                title={getRankFilterSummary(axisField, t)}
              >
                {getRankFilterSummary(axisField, t)}
              </p>
            ) : null}

            <button
              type="button"
              disabled={!axisField.isFiltered}
              data-testid="pivot-table-grid-clear-filter"
              className="w-full rounded-md px-2 py-2 text-left text-[12px] text-red-700 hover:bg-red-50 focus:outline-none focus:ring-2 focus:ring-red-500/30 disabled:cursor-default disabled:text-gray-300 disabled:hover:bg-transparent"
              onClick={() => runCommand(axisField.clearFiltersCommand)}
            >
              {t("pivotTable.clearFieldFilter", { label: fieldLabel })}
            </button>
          </div>
        </div>

        {errorCode ? (
          <p
            role="alert"
            className="mx-3 mb-3 rounded-md bg-red-50 px-2.5 py-2 text-[11px] text-red-700"
          >
            {getPivotTableCommandErrorMessage(errorCode, t)}
          </p>
        ) : null}
      </div>
    </div>,
    document.body,
  );
}

function getRankFilterSummary(
  axisField: SpreadsheetPivotTableAxisFieldReadModel,
  t: ReturnType<typeof useUiStrings>["t"],
): string {
  const filter = axisField.rankFilter;
  const measure = filter.measures.find(
    (candidate) => candidate.id === filter.measureId,
  )?.label ?? "";
  return t("pivotTable.rankFilterSummary", {
    count: String(filter.count),
    direction: t(`pivotTable.rankFilter.${filter.direction}`),
    measure,
  });
}

function getValueFilterSummary(
  axisField: SpreadsheetPivotTableAxisFieldReadModel,
  t: ReturnType<typeof useUiStrings>["t"],
): string {
  const filter = axisField.valueFilter;
  const measure = filter.measures.find(
    (candidate) => candidate.id === filter.measureId,
  )?.label ?? "";
  const operands = filter.operator === "between"
    || filter.operator === "notBetween"
    ? `${filter.value} – ${filter.secondValue}`
    : filter.value;
  return `${measure} · ${t(
    `pivotTable.valueFilter.${filter.operator}`,
  )} ${operands}`;
}

function getSortOptionLabel(
  option: SpreadsheetPivotTableSortCommandOption,
  t: ReturnType<typeof useUiStrings>["t"],
): string {
  if (option.kind === "none") return t("pivotTable.sort.none");
  if (option.kind === "label") {
    return t(
      option.direction === "ascending"
        ? "pivotTable.sort.labelAscending"
        : "pivotTable.sort.labelDescending",
    );
  }
  return t(
    option.direction === "ascending"
      ? "pivotTable.sort.valueAscending"
      : "pivotTable.sort.valueDescending",
    { measure: option.measureCaption ?? "" },
  );
}
