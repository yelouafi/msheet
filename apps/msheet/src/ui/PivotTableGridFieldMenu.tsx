import {
  useMemo,
  useState,
} from "react";
import { createPortal } from "react-dom";
import type {
  SpreadsheetPivotTableAxisFieldReadModel,
  SpreadsheetPivotTableFieldCommand,
  SpreadsheetPivotTableFieldCommandErrorCode,
  SpreadsheetPivotTableFieldCommandResult,
} from "./spreadsheet-ui-session";
import {
  SortAscendingIcon,
  SortDescendingIcon,
} from "./icons";
import { SortButton } from "./filter-header-menu-controls";
import {
  FilterValueChecklist,
  filterValueChecklistOptions,
} from "./filter-value-checklist";
import { setsEqual } from "./filter-header-menu-utils";
import { getPivotTableCommandErrorMessage } from "./pivot-table-error-message";
import type { MaybePromise } from "./maybe-promise";
import { usePopoverFocus } from "./use-popover-focus";
import { useUiStrings } from "./ui-i18n";

type LabelFilterOperator =
  SpreadsheetPivotTableAxisFieldReadModel["labelFilter"]["operator"];
type ValueFilterOperator =
  SpreadsheetPivotTableAxisFieldReadModel["valueFilter"]["operator"];
type RankFilterDirection =
  SpreadsheetPivotTableAxisFieldReadModel["rankFilter"]["direction"];

const LABEL_FILTER_OPERATORS: readonly LabelFilterOperator[] = [
  "equals",
  "notEquals",
  "beginsWith",
  "endsWith",
  "contains",
  "doesNotContain",
];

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

const PIVOT_TABLE_GRID_FIELD_MENU_OWNER_ID =
  "pivot-table-grid-field-menu";

interface PivotTableGridFieldMenuProps {
  anchorRect: DOMRect;
  axisField: SpreadsheetPivotTableAxisFieldReadModel;
  fieldLabel: string;
  onClose(): void;
  onReturnFocus?(): void;
  onCommand(
    command: SpreadsheetPivotTableFieldCommand,
  ): MaybePromise<SpreadsheetPivotTableFieldCommandResult>;
  onOpenLabelFilter(operator: LabelFilterOperator): void;
  onOpenRankFilter(direction: RankFilterDirection): void;
  onOpenValueFilter(operator: ValueFilterOperator): void;
}

export function PivotTableGridFieldMenu({
  anchorRect,
  axisField,
  fieldLabel,
  onClose,
  onReturnFocus,
  onCommand,
  onOpenLabelFilter,
  onOpenRankFilter,
  onOpenValueFilter,
}: PivotTableGridFieldMenuProps) {
  const { t } = useUiStrings();
  const itemFilter = axisField.itemFilter;
  const [search, setSearch] = useState("");
  const [selectedKeys, setSelectedKeys] = useState(
    () => new Set(itemFilter?.selectedMemberKeys ?? []),
  );
  const [sortBy, setSortBy] = useState(
    () => getSortById(axisField.sortOptionId),
  );
  const [errorCode, setErrorCode] =
    useState<SpreadsheetPivotTableFieldCommandErrorCode | null>(null);

  const memberOptions = useMemo(
    () => itemFilter?.members.map((member) => ({
      key: member.key,
      label: member.isBlank
        ? t("pivotTable.filterBlank")
        : member.label || t("pivotTable.filterEmptyString"),
      count: member.count,
    })) ?? [],
    [itemFilter, t],
  );
  const filteredMembers = useMemo(
    () => filterValueChecklistOptions(memberOptions, search),
    [memberOptions, search],
  );
  const selectionChanged = itemFilter
    ? !setsEqual(
        selectedKeys,
        new Set(itemFilter.selectedMemberKeys),
      )
    : false;
  const sortDirection = axisField.sortOptionId.endsWith(":ascending")
    ? "ascending"
    : axisField.sortOptionId.endsWith(":descending")
      ? "descending"
      : null;
  const labelFilterSummary = axisField.labelFilter.isActive
    ? t("pivotTable.labelFilterActiveSummary", {
        operator: t(
          `pivotTable.labelFilter.${axisField.labelFilter.operator}`,
        ),
        value: axisField.labelFilter.value,
      })
    : null;
  const valueFilterMeasure = axisField.valueFilter.measures.find(
    (measure) => measure.id === axisField.valueFilter.measureId,
  );
  const valueFilterSummary = axisField.valueFilter.isActive
    ? t(
        axisField.valueFilter.operator === "between"
          || axisField.valueFilter.operator === "notBetween"
          ? "pivotTable.valueFilterRangeActiveSummary"
          : "pivotTable.valueFilterActiveSummary",
        {
          measure:
            valueFilterMeasure?.label ?? axisField.valueFilter.measureId,
          operator: t(
            `pivotTable.valueFilter.${axisField.valueFilter.operator}`,
          ),
          value: axisField.valueFilter.value,
          secondValue: axisField.valueFilter.secondValue,
        },
      )
    : null;
  const rankFilterMeasure = axisField.rankFilter.measures.find(
    (measure) => measure.id === axisField.rankFilter.measureId,
  );
  const rankFilterSummary = axisField.rankFilter.isActive
    ? t("pivotTable.rankFilterActiveSummary", {
        direction: t(
          `pivotTable.rankFilter.${axisField.rankFilter.direction}`,
        ),
        count: axisField.rankFilter.count,
        measure: rankFilterMeasure?.label ?? axisField.rankFilter.measureId,
      })
    : null;
  const { closeAndRestoreFocus } = usePopoverFocus({
    onClose,
    onReturnFocus,
    ownerId: PIVOT_TABLE_GRID_FIELD_MENU_OWNER_ID,
  });

  const runCommand = async (command: SpreadsheetPivotTableFieldCommand) => {
    const result = await onCommand(command);
    if (result.ok) {
      closeAndRestoreFocus();
      return;
    }
    setErrorCode(result.code);
  };

  const runSort = (direction: "ascending" | "descending") => {
    if (sortBy === "none") return;
    const option = axisField.sortOptions.find(
      (candidate) => candidate.id === `${sortBy}:${direction}`,
    );
    if (option) runCommand(option.command);
  };

  const menuWidth = 344;
  const menuHeight = 570;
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
      onPointerDown={closeAndRestoreFocus}
    >
      <div
        id={PIVOT_TABLE_GRID_FIELD_MENU_OWNER_ID}
        role="dialog"
        aria-modal="true"
        aria-label={t("pivotTable.gridFieldMenuTitle", {
          label: fieldLabel,
        })}
        data-menu-owned-by={PIVOT_TABLE_GRID_FIELD_MENU_OWNER_ID}
        data-testid="pivot-table-grid-field-menu"
        style={{ left, top, width: menuWidth }}
        className="fixed overflow-hidden rounded-xl border border-gray-300 bg-white shadow-[0_18px_48px_rgba(15,23,42,0.24)]"
        onKeyDown={(event) => event.stopPropagation()}
        onPointerDown={(event) => event.stopPropagation()}
      >
        <div className="border-b border-gray-200 px-4 py-2.5 text-center">
          <h3 className="truncate text-[13px] font-medium text-gray-700">
            {fieldLabel}
          </h3>
        </div>

        <div className="space-y-3 px-4 py-3">
          <section aria-label={t("pivotTable.sort")}>
            <h4 className="mb-2 text-[13px] font-semibold text-gray-900">
              {t("pivotTable.sort")}
            </h4>
            <div className="grid grid-cols-2 gap-2">
              <SortButton
                active={sortDirection === "ascending"}
                testId="pivot-table-grid-sort-ascending"
                icon={<SortAscendingIcon />}
                label={t("pivotTable.sortAscending")}
                tone="green"
                onClick={() => runSort("ascending")}
              />
              <SortButton
                active={sortDirection === "descending"}
                testId="pivot-table-grid-sort-descending"
                icon={<SortDescendingIcon />}
                label={t("pivotTable.sortDescending")}
                tone="green"
                onClick={() => runSort("descending")}
              />
            </div>

            <label className="mt-2 grid grid-cols-[76px_1fr] items-center gap-2">
              <span className="text-[12px] text-gray-700">
                {t("pivotTable.sortBy")}:
              </span>
              <select
                aria-label={t("pivotTable.sortField", { label: fieldLabel })}
                data-testid="pivot-table-grid-field-sort"
                value={sortBy}
                className="h-8 min-w-0 rounded-md border border-gray-200 bg-gray-50 px-2 text-[12px] text-gray-800 outline-none focus:border-green-700"
                onChange={(event) => {
                  const nextSortBy = event.currentTarget.value;
                  setSortBy(nextSortBy);
                  setErrorCode(null);
                  if (nextSortBy !== "none") return;
                  const option = axisField.sortOptions.find(
                    (candidate) => candidate.kind === "none",
                  );
                  if (option) runCommand(option.command);
                }}
              >
                <option value="none">{t("pivotTable.sort.none")}</option>
                <option value="label">{fieldLabel}</option>
                {axisField.valueFilter.measures.map((measure) => (
                  <option key={measure.id} value={`value:${measure.id}`}>
                    {measure.label}
                  </option>
                ))}
              </select>
            </label>
          </section>

          <section className="border-t border-gray-200 pt-2.5">
            <h4 className="mb-2 text-[13px] font-semibold text-gray-900">
              {t("pivotTable.filter")}
            </h4>
            <label className="grid grid-cols-[76px_1fr] items-center gap-2">
              <span className="text-[12px] text-gray-700">
                {t("pivotTable.filterByLabel")}:
              </span>
              <select
                aria-label={t("pivotTable.labelFilters")}
                data-testid="pivot-table-grid-label-filter"
                value=""
                className="h-8 min-w-0 rounded-md border border-gray-200 bg-gray-50 px-2 text-[12px] text-gray-800 outline-none focus:border-green-700"
                onChange={(event) => {
                  const operator =
                    event.currentTarget.value as LabelFilterOperator | "";
                  if (!operator) return;
                  onOpenLabelFilter(operator);
                  onClose();
                }}
              >
                <option value="">{t("pivotTable.filterChooseOne")}</option>
                {LABEL_FILTER_OPERATORS.map((operator) => (
                  <option key={operator} value={operator}>
                    {t(`pivotTable.labelFilter.${operator}`)}
                  </option>
                ))}
              </select>
            </label>

            <label className="mt-2 grid grid-cols-[76px_1fr] items-center gap-2">
              <span className="text-[12px] text-gray-700">
                {t("pivotTable.filterByValue")}:
              </span>
              <select
                aria-label={t("pivotTable.valueFilters")}
                data-testid="pivot-table-grid-value-filter"
                value=""
                className="h-8 min-w-0 rounded-md border border-gray-200 bg-gray-50 px-2 text-[12px] text-gray-800 outline-none focus:border-green-700"
                onChange={(event) => {
                  const selection = event.currentTarget.value;
                  if (selection.startsWith("value:")) {
                    onOpenValueFilter(
                      selection.slice("value:".length) as ValueFilterOperator,
                    );
                    onClose();
                    return;
                  }
                  if (selection.startsWith("rank:")) {
                    onOpenRankFilter(
                      selection.slice("rank:".length) as RankFilterDirection,
                    );
                    onClose();
                  }
                }}
              >
                <option value="">{t("pivotTable.filterChooseOne")}</option>
                <optgroup label={t("pivotTable.valueFilters")}>
                  {VALUE_FILTER_OPERATORS.map((operator) => (
                    <option key={operator} value={`value:${operator}`}>
                      {t(`pivotTable.valueFilter.${operator}`)}
                    </option>
                  ))}
                </optgroup>
                <optgroup label={t("pivotTable.top10Filter")}>
                  <option value="rank:top">
                    {t("pivotTable.rankFilter.top")} 10
                  </option>
                  <option value="rank:bottom">
                    {t("pivotTable.rankFilter.bottom")} 10
                  </option>
                </optgroup>
              </select>
            </label>

            {labelFilterSummary || valueFilterSummary || rankFilterSummary ? (
              <div
                aria-label={t("pivotTable.activeFilterConditions")}
                className="mt-2 rounded-md border border-green-200 bg-green-50 px-2.5 py-2"
                data-testid="pivot-table-grid-active-filter-conditions"
              >
                <p className="mb-1 text-[10px] font-semibold uppercase tracking-wide text-green-800">
                  {t("pivotTable.activeFilterConditions")}
                </p>
                <div className="space-y-0.5 text-[11px] leading-4 text-green-950">
                  {labelFilterSummary ? (
                    <p data-testid="pivot-table-grid-label-filter-summary">
                      {labelFilterSummary}
                    </p>
                  ) : null}
                  {valueFilterSummary ? (
                    <p data-testid="pivot-table-grid-value-filter-summary">
                      {valueFilterSummary}
                    </p>
                  ) : null}
                  {rankFilterSummary ? (
                    <p data-testid="pivot-table-grid-rank-filter-summary">
                      {rankFilterSummary}
                    </p>
                  ) : null}
                </div>
              </div>
            ) : null}
          </section>

          {itemFilter ? (
            <section>
              <FilterValueChecklist
                ariaLabel={t("pivotTable.filterSearch", {
                  label: fieldLabel,
                })}
                filteredOptions={filteredMembers}
                maxListHeight={172}
                noMatchesLabel={t("pivotTable.filterNoMatches")}
                search={search}
                searchPlaceholder={t("pivotTable.filterSearchPlaceholder")}
                selectAllLabel={t("pivotTable.filterSelectAll")}
                selectedKeys={selectedKeys}
                selectionSummary={t("pivotTable.filterSelected", {
                  selected: selectedKeys.size,
                  total: itemFilter.members.length,
                })}
                testIds={{
                  search: "pivot-table-grid-filter-search",
                  selectAll: "pivot-table-grid-filter-select-all",
                  option: (index) =>
                    `pivot-table-grid-filter-member-${index}`,
                }}
                tone="green"
                onSearchChange={setSearch}
                onToggleAllVisible={(checked) => {
                  setSelectedKeys((current) => {
                    const next = new Set(current);
                    for (const member of filteredMembers) {
                      if (checked) next.add(member.key);
                      else next.delete(member.key);
                    }
                    return next;
                  });
                }}
                onToggleOption={(key, checked) => {
                  setSelectedKeys((current) => {
                    const next = new Set(current);
                    if (checked) next.add(key);
                    else next.delete(key);
                    return next;
                  });
                }}
              />
            </section>
          ) : null}
        </div>

        {errorCode ? (
          <p
            role="alert"
            className="mx-4 mb-2 rounded-md border border-red-200 bg-red-50 px-2.5 py-2 text-[11px] text-red-700"
          >
            {getPivotTableCommandErrorMessage(errorCode, t)}
          </p>
        ) : null}

        <div className="flex items-center justify-between border-t border-gray-200 px-4 py-2.5">
          <button
            type="button"
            disabled={!axisField.isFiltered}
            data-testid="pivot-table-grid-clear-field-filter"
            className="rounded px-2 py-1 text-[11px] font-medium text-gray-600 hover:bg-gray-100 disabled:cursor-default disabled:text-gray-300 disabled:hover:bg-transparent"
            onClick={() => runCommand(axisField.clearFiltersCommand)}
          >
            {t("pivotTable.filterClear")}
          </button>
          <div className="flex items-center gap-1.5">
            <button
              type="button"
              data-testid="pivot-table-grid-filter-cancel"
              className="rounded px-2.5 py-1 text-[11px] text-gray-600 hover:bg-gray-100"
              onClick={closeAndRestoreFocus}
            >
              {t("pivotTable.filterCancel")}
            </button>
            <button
              type="button"
              disabled={
                !itemFilter
                || selectedKeys.size === 0
                || !selectionChanged
              }
              data-testid="pivot-table-grid-filter-apply"
              className="rounded bg-green-700 px-3 py-1 text-[11px] font-medium text-white hover:bg-green-800 disabled:cursor-default disabled:bg-green-200"
              onClick={() => {
                if (!itemFilter) return;
                runCommand({
                  ...itemFilter.applyCommand,
                  selectedMemberKeys: [...selectedKeys],
                });
              }}
            >
              {t("pivotTable.filterApply")}
            </button>
          </div>
        </div>
      </div>
    </div>,
    document.body,
  );
}

function getSortById(sortOptionId: string): string {
  if (sortOptionId.startsWith("value:")) {
    const lastSeparator = sortOptionId.lastIndexOf(":");
    return sortOptionId.slice(0, lastSeparator);
  }
  if (sortOptionId.startsWith("label:")) return "label";
  return "label";
}
