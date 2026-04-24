import { createPortal } from "react-dom";
import { useDeferredValue, useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import type { WorksheetFilterCriterion } from "../engine/core/types";
import { getWorksheetFilterCriterionKey } from "../engine/filters";
import { ClearFilterIcon, SortAscendingIcon, SortDescendingIcon } from "./icons";
import { useUiStrings } from "./ui-i18n";

const MENU_WIDTH = 288;
const VIEWPORT_PADDING = 8;

export interface FilterHeaderOption {
  key: string;
  label: string;
  count: number;
  criterion: WorksheetFilterCriterion;
}

interface FilterHeaderMenuProps {
  x: number;
  y: number;
  columnLabel: string;
  options: FilterHeaderOption[];
  activeCriterion?: WorksheetFilterCriterion;
  onSortAscending: () => boolean;
  onSortDescending: () => boolean;
  onApplyCriterion: (criterion: WorksheetFilterCriterion | null) => void;
  onClearFilter: () => void;
  onClose: () => void;
}

function buildDefaultSelection(options: FilterHeaderOption[]): Set<string> {
  return new Set(options.map((option) => option.key));
}

function getInitialSelection(
  options: FilterHeaderOption[],
  activeCriterion?: WorksheetFilterCriterion,
): Set<string> {
  if (!activeCriterion) return buildDefaultSelection(options);

  switch (activeCriterion.type) {
    case "blank":
    case "equals":
      return new Set(
        options
          .filter((option) => getWorksheetFilterCriterionKey(option.criterion) === getWorksheetFilterCriterionKey(activeCriterion))
          .map((option) => option.key),
      );
    case "oneOf": {
      const selectedKeys = new Set<string>();
      if (activeCriterion.includeBlank) {
        const blankKey = getWorksheetFilterCriterionKey({ type: "blank" });
        for (const option of options) {
          if (getWorksheetFilterCriterionKey(option.criterion) === blankKey) {
            selectedKeys.add(option.key);
          }
        }
      }

      for (const value of activeCriterion.values) {
        const equalsKey = getWorksheetFilterCriterionKey({ type: "equals", value });
        for (const option of options) {
          if (getWorksheetFilterCriterionKey(option.criterion) === equalsKey) {
            selectedKeys.add(option.key);
          }
        }
      }
      return selectedKeys;
    }
    default:
      return buildDefaultSelection(options);
  }
}

function setsEqual(left: ReadonlySet<string>, right: ReadonlySet<string>): boolean {
  if (left.size !== right.size) return false;
  for (const key of left) {
    if (!right.has(key)) return false;
  }
  return true;
}

function buildCriterionFromSelection(
  options: FilterHeaderOption[],
  selectedKeys: ReadonlySet<string>,
): WorksheetFilterCriterion | null {
  if (selectedKeys.size === 0 || selectedKeys.size === options.length) {
    return null;
  }

  const selectedOptions = options.filter((option) => selectedKeys.has(option.key));
  if (selectedOptions.length === 1) {
    return selectedOptions[0]?.criterion ?? null;
  }

  const values: Array<string | number | boolean> = [];
  let includeBlank = false;
  for (const option of selectedOptions) {
    if (option.criterion.type === "blank") {
      includeBlank = true;
      continue;
    }
    if (option.criterion.type === "equals") {
      values.push(option.criterion.value);
    }
  }

  return {
    type: "oneOf",
    values,
    includeBlank: includeBlank || undefined,
  };
}

export function FilterHeaderMenu({
  x,
  y,
  columnLabel,
  options,
  activeCriterion,
  onSortAscending,
  onSortDescending,
  onApplyCriterion,
  onClearFilter,
  onClose,
}: FilterHeaderMenuProps) {
  const { t } = useUiStrings();
  const rootRef = useRef<HTMLDivElement>(null);
  const searchInputRef = useRef<HTMLInputElement>(null);
  const initialSelection = useMemo(
    () => getInitialSelection(options, activeCriterion),
    [activeCriterion, options],
  );
  const [position, setPosition] = useState({ left: x, top: y });
  const [search, setSearch] = useState("");
  const [selectedKeys, setSelectedKeys] = useState<Set<string>>(initialSelection);
  const deferredSearch = useDeferredValue(search.trim().toLowerCase());

  useEffect(() => {
    setSelectedKeys(initialSelection);
    setSearch("");
  }, [initialSelection]);

  useEffect(() => {
    searchInputRef.current?.focus();
    searchInputRef.current?.select();
  }, []);

  useLayoutEffect(() => {
    if (typeof window === "undefined") return;

    const menuHeight = rootRef.current?.offsetHeight ?? 420;
    const left = Math.min(
      window.innerWidth - MENU_WIDTH - VIEWPORT_PADDING,
      Math.max(VIEWPORT_PADDING, x),
    );
    const top = Math.min(
      window.innerHeight - menuHeight - VIEWPORT_PADDING,
      Math.max(VIEWPORT_PADDING, y),
    );
    setPosition({ left, top });
  }, [x, y, options.length, deferredSearch]);

  useEffect(() => {
    const handlePointerDown = (event: PointerEvent) => {
      if (rootRef.current?.contains(event.target as Node)) return;
      onClose();
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") onClose();
    };
    const handleWindowChange = () => onClose();

    document.addEventListener("pointerdown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    window.addEventListener("blur", handleWindowChange);
    window.addEventListener("resize", handleWindowChange);
    window.addEventListener("scroll", handleWindowChange, true);

    return () => {
      document.removeEventListener("pointerdown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
      window.removeEventListener("blur", handleWindowChange);
      window.removeEventListener("resize", handleWindowChange);
      window.removeEventListener("scroll", handleWindowChange, true);
    };
  }, [onClose]);

  const filteredOptions = useMemo(() => {
    if (!deferredSearch) return options;
    return options.filter((option) => option.label.toLowerCase().includes(deferredSearch));
  }, [deferredSearch, options]);

  const isDirty = useMemo(
    () => !setsEqual(initialSelection, selectedKeys),
    [initialSelection, selectedKeys],
  );
  const canApply = selectedKeys.size > 0 && isDirty;
  const allSelected = selectedKeys.size === options.length;

  if (typeof document === "undefined") {
    return null;
  }

  return createPortal(
    <div
      ref={rootRef}
      data-testid="filter-header-menu"
      role="dialog"
      aria-label={t("filterMenu.optionsForColumn", { label: columnLabel })}
      onPointerDown={(event) => event.stopPropagation()}
      onMouseDown={(event) => event.stopPropagation()}
      className="fixed z-[72] rounded-md border border-gray-300 bg-white p-2 shadow-[0_12px_36px_rgba(15,23,42,0.18)]"
      style={{
        left: `${position.left}px`,
        top: `${position.top}px`,
        width: `${MENU_WIDTH}px`,
      }}
    >
      <div className="flex items-start justify-between gap-3 px-1 pb-2">
        <div className="min-w-0">
          <div className="truncate text-[12px] font-semibold text-gray-900">{columnLabel}</div>
          <div className="text-[11px] text-gray-500">
            {t("filterMenu.selectionSummary", {
              selected: selectedKeys.size,
              total: options.length,
            })}
          </div>
        </div>
        {activeCriterion ? (
          <button
            type="button"
            data-testid="filter-header-menu-clear-filter"
            className="inline-flex shrink-0 items-center gap-1 rounded px-1.5 py-1 text-[11px] font-medium text-gray-500 hover:bg-gray-100 hover:text-gray-700"
            onClick={() => {
              onClearFilter();
              onClose();
            }}
          >
            <ClearFilterIcon />
            <span>{t("contextMenu.clearFilter")}</span>
          </button>
        ) : null}
      </div>

      <div className="grid grid-cols-2 gap-2 px-1 pb-2">
        <button
          type="button"
          data-testid="filter-header-menu-sort-ascending"
          className="inline-flex items-center justify-center gap-1.5 rounded border border-gray-300 px-2 py-1.5 text-[12px] font-medium text-gray-700 hover:bg-gray-50"
          onClick={() => {
            if (onSortAscending()) {
              onClose();
            }
          }}
        >
          <SortAscendingIcon />
          <span>{t("filterMenu.sortAscending")}</span>
        </button>
        <button
          type="button"
          data-testid="filter-header-menu-sort-descending"
          className="inline-flex items-center justify-center gap-1.5 rounded border border-gray-300 px-2 py-1.5 text-[12px] font-medium text-gray-700 hover:bg-gray-50"
          onClick={() => {
            if (onSortDescending()) {
              onClose();
            }
          }}
        >
          <SortDescendingIcon />
          <span>{t("filterMenu.sortDescending")}</span>
        </button>
      </div>

      <div className="px-1 pb-2">
        <input
          ref={searchInputRef}
          data-testid="filter-header-menu-search"
          aria-label={t("filterMenu.searchLabel", { label: columnLabel })}
          type="text"
          value={search}
          onChange={(event) => setSearch(event.target.value)}
          placeholder={t("filterMenu.searchPlaceholder")}
          className="w-full rounded border border-gray-300 bg-white px-2.5 py-1.5 text-[13px] text-gray-700 outline-none placeholder:text-gray-400 focus:border-blue-400 focus:ring-2 focus:ring-blue-100"
        />
      </div>

      <div className="flex items-center justify-between px-1 pb-2 text-[11px] font-medium">
        <button
          type="button"
          data-testid="filter-header-menu-select-all"
          className="rounded px-1.5 py-1 text-blue-700 hover:bg-blue-50"
          onClick={() => setSelectedKeys(buildDefaultSelection(options))}
        >
          {t("filterMenu.selectAll")}
        </button>
        <button
          type="button"
          data-testid="filter-header-menu-clear-selection"
          className="rounded px-1.5 py-1 text-gray-500 hover:bg-gray-100 hover:text-gray-700"
          onClick={() => setSelectedKeys(new Set())}
        >
          {t("filterMenu.clearSelection")}
        </button>
      </div>

      <div className="max-h-64 overflow-y-auto rounded border border-gray-200 bg-gray-50/50">
        {filteredOptions.length > 0 ? (
          filteredOptions.map((option, index) => {
            const checked = selectedKeys.has(option.key);
            const inputId = `filter-header-menu-option-${index}`;
            return (
              <div
                key={option.key}
                data-testid={`filter-header-menu-option-${index}`}
                className="flex items-center gap-3 border-b border-gray-100 px-3 py-2 last:border-b-0 hover:bg-white"
              >
                <input
                  id={inputId}
                  type="checkbox"
                  checked={checked}
                  onChange={(event) => {
                    const nextChecked = event.target.checked;
                    setSelectedKeys((current) => {
                      const next = new Set(current);
                      if (nextChecked) {
                        next.add(option.key);
                      } else {
                        next.delete(option.key);
                      }
                      return next;
                    });
                  }}
                  className="h-4 w-4 rounded border-gray-300 text-blue-600 focus:ring-blue-500"
                />
                <label htmlFor={inputId} className="min-w-0 flex-1 cursor-pointer truncate text-[13px] text-gray-700">
                  {option.label}
                </label>
                <span className="shrink-0 text-[11px] text-gray-400">{option.count}</span>
              </div>
            );
          })
        ) : (
          <div className="px-3 py-6 text-center text-[12px] text-gray-400">{t("filterMenu.noMatches")}</div>
        )}
      </div>

      <div className="flex items-center justify-between gap-3 px-1 pt-3">
        <div className="text-[11px] text-gray-500">
          {allSelected ? t("filterMenu.allValuesShown") : t("filterMenu.filteredSelectionReady")}
        </div>
        <div className="flex items-center gap-2">
          <button
            type="button"
            data-testid="filter-header-menu-cancel"
            className="rounded border border-gray-300 px-3 py-1.5 text-[12px] font-medium text-gray-600 hover:bg-gray-50"
            onClick={onClose}
          >
            {t("filterMenu.cancel")}
          </button>
          <button
            type="button"
            data-testid="filter-header-menu-apply"
            disabled={!canApply}
            className={`rounded px-3 py-1.5 text-[12px] font-medium ${
              canApply
                ? "bg-blue-600 text-white hover:bg-blue-700"
                : "cursor-not-allowed bg-gray-200 text-gray-500"
            }`}
            onClick={() => {
              onApplyCriterion(buildCriterionFromSelection(options, selectedKeys));
              onClose();
            }}
          >
            {t("filterMenu.apply")}
          </button>
        </div>
      </div>
    </div>,
    document.body,
  );
}
