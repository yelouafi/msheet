import {
  useEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import { createPortal } from "react-dom";
import type {
  SpreadsheetPivotTableAxisFieldReadModel,
  SpreadsheetPivotTableFieldCommand,
  SpreadsheetPivotTableFieldCommandErrorCode,
  SpreadsheetPivotTableFieldCommandResult,
} from "./spreadsheet-ui-session";
import { SearchIcon } from "./icons";
import { getPivotTableCommandErrorMessage } from "./pivot-table-error-message";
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

interface PivotTableGridFieldMenuProps {
  anchorRect: DOMRect;
  axisField: SpreadsheetPivotTableAxisFieldReadModel;
  fieldLabel: string;
  onClose(): void;
  onCommand(
    command: SpreadsheetPivotTableFieldCommand,
  ): SpreadsheetPivotTableFieldCommandResult;
  onOpenLabelFilter(operator: LabelFilterOperator): void;
  onOpenRankFilter(direction: RankFilterDirection): void;
  onOpenValueFilter(operator: ValueFilterOperator): void;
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
  const itemFilter = axisField.itemFilter;
  const searchRef = useRef<HTMLInputElement>(null);
  const selectAllRef = useRef<HTMLInputElement>(null);
  const [search, setSearch] = useState("");
  const [selectedKeys, setSelectedKeys] = useState(
    () => new Set(itemFilter?.selectedMemberKeys ?? []),
  );
  const [sortBy, setSortBy] = useState(
    () => getSortById(axisField.sortOptionId),
  );
  const [errorCode, setErrorCode] =
    useState<SpreadsheetPivotTableFieldCommandErrorCode | null>(null);

  const normalizedSearch = search.trim().toLocaleLowerCase();
  const filteredMembers = useMemo(
    () => itemFilter
      ? (
          normalizedSearch
            ? itemFilter.members.filter((member) => (
                (member.isBlank
                  ? t("pivotTable.filterBlank")
                  : member.label
                ).toLocaleLowerCase().includes(normalizedSearch)
              ))
            : itemFilter.members
        )
      : [],
    [itemFilter, normalizedSearch, t],
  );
  const allVisibleSelected = filteredMembers.length > 0
    && filteredMembers.every((member) => selectedKeys.has(member.key));
  const someVisibleSelected = filteredMembers.some(
    (member) => selectedKeys.has(member.key),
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

  useEffect(() => {
    searchRef.current?.focus();
  }, []);

  useEffect(() => {
    if (!selectAllRef.current) return;
    selectAllRef.current.indeterminate =
      someVisibleSelected && !allVisibleSelected;
  }, [allVisibleSelected, someVisibleSelected]);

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
              <button
                type="button"
                data-testid="pivot-table-grid-sort-ascending"
                disabled={sortBy === "none"}
                className={`h-9 rounded border px-2 text-[12px] font-medium transition disabled:cursor-default disabled:text-gray-300 ${
                  sortDirection === "ascending"
                    ? "border-green-700 bg-green-50 text-green-800"
                    : "border-gray-300 bg-gray-50 text-gray-800 hover:bg-white"
                }`}
                onClick={() => runSort("ascending")}
              >
                <span className="mr-1 text-green-700">A↧Z</span>
                {t("pivotTable.sortAscending")}
              </button>
              <button
                type="button"
                data-testid="pivot-table-grid-sort-descending"
                disabled={sortBy === "none"}
                className={`h-9 rounded border px-2 text-[12px] font-medium transition disabled:cursor-default disabled:text-gray-300 ${
                  sortDirection === "descending"
                    ? "border-green-700 bg-green-50 text-green-800"
                    : "border-gray-300 bg-gray-50 text-gray-800 hover:bg-white"
                }`}
                onClick={() => runSort("descending")}
              >
                <span className="mr-1 text-green-700">Z↧A</span>
                {t("pivotTable.sortDescending")}
              </button>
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
          </section>

          {itemFilter ? (
            <section>
              <div className="relative">
                <span className="pointer-events-none absolute inset-y-0 left-2 flex items-center text-gray-400">
                  <SearchIcon />
                </span>
                <input
                  ref={searchRef}
                  type="search"
                  value={search}
                  data-testid="pivot-table-grid-filter-search"
                  aria-label={t("pivotTable.filterSearch", {
                    label: fieldLabel,
                  })}
                  placeholder={t("pivotTable.filterSearchPlaceholder")}
                  className="h-8 w-full rounded-md border border-gray-200 bg-white pl-7 pr-2 text-[12px] text-gray-800 outline-none focus:border-green-700 focus:ring-2 focus:ring-green-600/20"
                  onChange={(event) => setSearch(event.target.value)}
                />
              </div>

              <div className="mt-2 rounded-md border border-gray-200 bg-white">
                <div className="max-h-[172px] overflow-y-auto px-1.5 py-1">
                  <label className="flex cursor-pointer items-center gap-2 rounded px-1.5 py-1 text-[12px] font-medium text-gray-700 hover:bg-gray-50">
                    <input
                      ref={selectAllRef}
                      type="checkbox"
                      checked={allVisibleSelected}
                      data-testid="pivot-table-grid-filter-select-all"
                      className="h-3.5 w-3.5 rounded border-gray-300 accent-green-700"
                      onChange={(event) => {
                        const checked = event.target.checked;
                        setSelectedKeys((current) => {
                          const next = new Set(current);
                          for (const member of filteredMembers) {
                            if (checked) next.add(member.key);
                            else next.delete(member.key);
                          }
                          return next;
                        });
                      }}
                    />
                    <span>{t("pivotTable.filterSelectAll")}</span>
                    <span className="ml-auto text-[10px] font-normal text-gray-400">
                      {t("pivotTable.filterSelected", {
                        selected: selectedKeys.size,
                        total: itemFilter.members.length,
                      })}
                    </span>
                  </label>

                  {filteredMembers.length > 0 ? (
                    filteredMembers.map((member, index) => {
                      const inputId =
                        `pivot-table-grid-filter-member-${index}`;
                      return (
                        <div
                          key={member.key}
                          data-testid={`pivot-table-grid-filter-member-${index}`}
                          className="flex items-center gap-2 rounded px-1.5 py-1 hover:bg-gray-50"
                        >
                          <input
                            id={inputId}
                            type="checkbox"
                            checked={selectedKeys.has(member.key)}
                            className="h-3.5 w-3.5 rounded border-gray-300 accent-green-700"
                            onChange={(event) => {
                              const checked = event.target.checked;
                              setSelectedKeys((current) => {
                                const next = new Set(current);
                                if (checked) next.add(member.key);
                                else next.delete(member.key);
                                return next;
                              });
                            }}
                          />
                          <label
                            htmlFor={inputId}
                            className="min-w-0 flex-1 cursor-pointer truncate text-[12px] text-gray-800"
                          >
                            {member.isBlank
                              ? t("pivotTable.filterBlank")
                              : member.label
                                || t("pivotTable.filterEmptyString")}
                          </label>
                          <span className="shrink-0 text-[10px] text-gray-400">
                            {member.count}
                          </span>
                        </div>
                      );
                    })
                  ) : (
                    <p className="px-2 py-5 text-center text-[12px] text-gray-400">
                      {t("pivotTable.filterNoMatches")}
                    </p>
                  )}
                </div>
              </div>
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
              className="rounded px-2.5 py-1 text-[11px] text-gray-600 hover:bg-gray-100"
              onClick={onClose}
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

function setsEqual(
  left: ReadonlySet<string>,
  right: ReadonlySet<string>,
): boolean {
  return left.size === right.size
    && [...left].every((value) => right.has(value));
}
