import { useEffect, useRef } from "react";
import type { FilterHeaderOption } from "./spreadsheet-ui-session";
import { SearchIcon } from "./icons";
import { fieldBaseClasses } from "./filter-header-menu-controls";
import { useUiStrings } from "./ui-i18n";

interface FilterHeaderMenuValuesSectionProps {
  columnLabel: string;
  search: string;
  filteredOptions: FilterHeaderOption[];
  selectedKeys: ReadonlySet<string>;
  onSearchChange: (search: string) => void;
  onToggleAllVisible: (checked: boolean) => void;
  onToggleOption: (key: string, checked: boolean) => void;
}

export function FilterHeaderMenuValuesSection({
  columnLabel,
  search,
  filteredOptions,
  selectedKeys,
  onSearchChange,
  onToggleAllVisible,
  onToggleOption,
}: FilterHeaderMenuValuesSectionProps) {
  const { t } = useUiStrings();
  const searchInputRef = useRef<HTMLInputElement>(null);
  const selectAllRef = useRef<HTMLInputElement>(null);
  const visibleAllSelected = (
    filteredOptions.length > 0
    && filteredOptions.every((option) => selectedKeys.has(option.key))
  );
  const visibleSomeSelected = filteredOptions.some((option) => selectedKeys.has(option.key));

  useEffect(() => {
    searchInputRef.current?.focus();
    searchInputRef.current?.select();
  }, []);

  useEffect(() => {
    if (!selectAllRef.current) return;
    selectAllRef.current.indeterminate = visibleSomeSelected && !visibleAllSelected;
  }, [visibleAllSelected, visibleSomeSelected]);

  return (
    <>
      <div className="relative">
        <span className="pointer-events-none absolute inset-y-0 left-2.5 flex items-center">
          <SearchIcon />
        </span>
        <input
          ref={searchInputRef}
          data-testid="filter-header-menu-search"
          aria-label={t("filterMenu.searchLabel", { label: columnLabel })}
          type="text"
          value={search}
          onChange={(event) => onSearchChange(event.target.value)}
          placeholder={t("filterMenu.searchPlaceholder")}
          className={`${fieldBaseClasses()} pl-7`}
        />
      </div>

      <div className="rounded-lg border border-gray-200 bg-white">
        <div className="max-h-52 overflow-y-auto px-2 py-1.5">
          <label className="mb-1 flex cursor-pointer items-center gap-2 rounded-md px-1.5 py-0.5 text-[12px] text-gray-800 hover:bg-gray-50">
            <input
              ref={selectAllRef}
              type="checkbox"
              data-testid="filter-header-menu-select-all-checkbox"
              checked={visibleAllSelected}
              onChange={(event) => onToggleAllVisible(event.target.checked)}
              className="h-3.5 w-3.5 rounded border-gray-300 accent-blue-600"
            />
            <span>{t("filterMenu.selectAllCheckbox")}</span>
          </label>

          {filteredOptions.length > 0 ? (
            filteredOptions.map((option, index) => {
              const checked = selectedKeys.has(option.key);
              const inputId = `filter-header-menu-option-${index}`;
              return (
                <div
                  key={option.key}
                  data-testid={`filter-header-menu-option-${index}`}
                  className="flex items-center gap-2 rounded-md px-1.5 py-0.5 hover:bg-gray-50"
                >
                  <input
                    id={inputId}
                    type="checkbox"
                    checked={checked}
                    onChange={(event) => onToggleOption(option.key, event.target.checked)}
                    className="h-3.5 w-3.5 rounded border-gray-300 accent-blue-600"
                  />
                  <label htmlFor={inputId} className="min-w-0 flex-1 cursor-pointer truncate text-[12px] text-gray-800">
                    {option.label}
                  </label>
                  <span className="shrink-0 text-[11px] text-gray-400">{option.count}</span>
                </div>
              );
            })
          ) : (
            <div className="px-2 py-4 text-center text-[12px] text-gray-400">{t("filterMenu.noMatches")}</div>
          )}
        </div>
      </div>
    </>
  );
}
