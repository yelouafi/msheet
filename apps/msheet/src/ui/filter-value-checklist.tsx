import {
  useEffect,
  useRef,
} from "react";
import { SearchIcon } from "./icons";

export interface FilterValueChecklistOption {
  key: string;
  label: string;
  count: number;
}

interface FilterValueChecklistTestIds {
  search: string;
  selectAll: string;
  option(index: number): string;
}

interface FilterValueChecklistProps {
  disabled?: boolean;
  ariaLabel: string;
  filteredOptions: readonly FilterValueChecklistOption[];
  maxListHeight?: number;
  noMatchesLabel: string;
  search: string;
  searchInputType?: "search" | "text";
  searchPlaceholder: string;
  selectAllLabel: string;
  selectedKeys: ReadonlySet<string>;
  selectionSummary?: string;
  selectSearchOnMount?: boolean;
  testIds: FilterValueChecklistTestIds;
  tone?: "blue" | "green";
  onSearchChange(search: string): void;
  onToggleAllVisible(checked: boolean): void;
  onToggleOption(key: string, checked: boolean): void;
}

export function FilterValueChecklist({
  disabled = false,
  ariaLabel,
  filteredOptions,
  maxListHeight = 208,
  noMatchesLabel,
  search,
  searchInputType = "search",
  searchPlaceholder,
  selectAllLabel,
  selectedKeys,
  selectionSummary,
  selectSearchOnMount = false,
  testIds,
  tone = "blue",
  onSearchChange,
  onToggleAllVisible,
  onToggleOption,
}: FilterValueChecklistProps) {
  const searchInputRef = useRef<HTMLInputElement>(null);
  const selectAllRef = useRef<HTMLInputElement>(null);
  const allVisibleSelected = (
    filteredOptions.length > 0
    && filteredOptions.every((option) => selectedKeys.has(option.key))
  );
  const someVisibleSelected = filteredOptions.some(
    (option) => selectedKeys.has(option.key),
  );
  const checkboxTone = tone === "green"
    ? "accent-green-700"
    : "accent-blue-600";
  const searchTone = tone === "green"
    ? "focus:border-green-700 focus:ring-green-600/20"
    : "focus:border-blue-500 focus:ring-blue-100";

  useEffect(() => {
    searchInputRef.current?.focus();
    if (selectSearchOnMount) searchInputRef.current?.select();
  }, [selectSearchOnMount]);

  useEffect(() => {
    if (!selectAllRef.current) return;
    selectAllRef.current.indeterminate =
      someVisibleSelected && !allVisibleSelected;
  }, [allVisibleSelected, someVisibleSelected]);

  return (
    <div className="space-y-2">
      <div className="relative">
        <span className="pointer-events-none absolute inset-y-0 left-2.5 flex items-center">
          <SearchIcon />
        </span>
        <input
          ref={searchInputRef}
          type={searchInputType}
          value={search}
          data-testid={testIds.search}
          aria-label={ariaLabel}
          placeholder={searchPlaceholder}
          className={`h-[30px] w-full rounded-md border border-gray-300 bg-white pl-7 pr-2 text-[12px] text-gray-800 outline-none transition ${searchTone}`}
          onChange={(event) => onSearchChange(event.target.value)}
        />
      </div>

      <div className="rounded-lg border border-gray-200 bg-white">
        <div
          className="overscroll-contain overflow-y-auto px-2 py-1.5"
          style={{ maxHeight: `${maxListHeight}px` }}
        >
          <label className="mb-1 flex cursor-pointer items-center gap-2 rounded-md px-1.5 py-0.5 text-[12px] text-gray-800 hover:bg-gray-50">
            <input
              ref={selectAllRef}
              disabled={disabled}
              type="checkbox"
              checked={allVisibleSelected}
              data-testid={testIds.selectAll}
              className={`h-3.5 w-3.5 rounded border-gray-300 ${checkboxTone}`}
              onChange={(event) => {
                onToggleAllVisible(event.target.checked);
              }}
            />
            <span>{selectAllLabel}</span>
            {selectionSummary ? (
              <span className="ml-auto text-[10px] font-normal text-gray-400">
                {selectionSummary}
              </span>
            ) : null}
          </label>

          {filteredOptions.length > 0 ? (
            filteredOptions.map((option, index) => {
              const optionTestId = testIds.option(index);
              const inputId = `${optionTestId}-checkbox`;
              return (
                <div
                  key={option.key}
                  data-testid={optionTestId}
                  className="flex items-center gap-2 rounded-md px-1.5 py-0.5 hover:bg-gray-50"
                >
                  <input
                    id={inputId}
                    disabled={disabled}
                    type="checkbox"
                    checked={selectedKeys.has(option.key)}
                    className={`h-3.5 w-3.5 rounded border-gray-300 ${checkboxTone}`}
                    onChange={(event) => {
                      onToggleOption(option.key, event.target.checked);
                    }}
                  />
                  <label
                    htmlFor={inputId}
                    className="min-w-0 flex-1 cursor-pointer truncate text-[12px] text-gray-800"
                  >
                    {option.label}
                  </label>
                  <span className="shrink-0 text-[11px] text-gray-400">
                    {option.count}
                  </span>
                </div>
              );
            })
          ) : (
            <div className="px-2 py-4 text-center text-[12px] text-gray-400">
              {noMatchesLabel}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

export function filterValueChecklistOptions<
  TOption extends FilterValueChecklistOption,
>(
  options: readonly TOption[],
  search: string,
): TOption[] {
  const normalizedSearch = search.trim().toLocaleLowerCase();
  if (!normalizedSearch) return [...options];
  return options.filter((option) => (
    option.label.toLocaleLowerCase().includes(normalizedSearch)
  ));
}
