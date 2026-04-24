import { memo, useEffect, useMemo, useState } from "react";
import { cellKey, colToLetter } from "../engine/core/cell-address";
import type { CellData } from "../engine/core/types";
import {
  criterionForCell,
  getWorksheetFilterCriterionKey,
} from "../engine/filters";
import { getCellLayoutRect, type GridLayoutMetrics, type GridWindow } from "../engine/layout";
import { normalizeBounds } from "../engine/merge-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { ChevronDownIcon, FilterIcon } from "./icons";
import { FilterHeaderMenu, type FilterHeaderOption } from "./FilterHeaderMenu";
import { useUiStrings } from "./ui-i18n";

interface FilterHeaderOverlayProps {
  layout: GridLayoutMetrics;
  visibleWindow: GridWindow;
  resolveDisplayText: (cell: CellData | undefined) => string;
}

interface FilterHeaderMenuState {
  col: number;
  x: number;
  y: number;
  columnLabel: string;
}

function sortFilterOptions(options: FilterHeaderOption[]): FilterHeaderOption[] {
  const collator = new Intl.Collator(undefined, {
    numeric: true,
    sensitivity: "base",
  });

  return [...options].sort((left, right) => {
    const leftBlank = left.criterion.type === "blank";
    const rightBlank = right.criterion.type === "blank";
    if (leftBlank !== rightBlank) {
      return leftBlank ? 1 : -1;
    }

    return collator.compare(left.label, right.label);
  });
}

export const FilterHeaderOverlay = memo(function FilterHeaderOverlay({
  layout,
  visibleWindow,
  resolveDisplayText,
}: FilterHeaderOverlayProps) {
  const sheet = useSpreadsheetStore((s) => s.sheets[s.activeSheetId]);
  const { t } = useUiStrings();
  const [menu, setMenu] = useState<FilterHeaderMenuState | null>(null);

  const filterBounds = useMemo(
    () => (sheet?.filters ? normalizeBounds(sheet.filters.range) : null),
    [sheet?.filters],
  );

  useEffect(() => {
    if (!filterBounds) {
      setMenu(null);
      return;
    }
    if (menu && (menu.col < filterBounds.topLeft.col || menu.col > filterBounds.bottomRight.col)) {
      setMenu(null);
    }
  }, [filterBounds, menu]);

  const filterColumns = useMemo(() => {
    if (!filterBounds) return [];

    const startCol = Math.max(filterBounds.topLeft.col, visibleWindow.colStart);
    const endCol = Math.min(filterBounds.bottomRight.col, visibleWindow.colEnd);
    const entries: Array<{
      col: number;
      left: number;
      top: number;
      width: number;
      height: number;
      headerLabel: string;
      filtered: boolean;
    }> = [];

    for (let col = startCol; col <= endCol; col += 1) {
      const rect = getCellLayoutRect(layout, { row: filterBounds.topLeft.row, col });
      if (!rect || rect.width <= 0 || rect.height <= 0) continue;

      const headerCell = sheet?.cells[cellKey(filterBounds.topLeft.row, col)];
      const headerLabel = resolveDisplayText(headerCell) || colToLetter(col);
      entries.push({
        col,
        left: rect.left,
        top: rect.top,
        width: rect.width,
        height: rect.height,
        headerLabel,
        filtered: !!sheet?.filters?.criteria[col],
      });
    }

    return entries;
  }, [
    filterBounds,
    layout,
    resolveDisplayText,
    sheet?.cells,
    sheet?.filters?.criteria,
    visibleWindow.colEnd,
    visibleWindow.colStart,
  ]);

  const menuOptions = useMemo(() => {
    if (!sheet?.filters || !filterBounds || !menu) return [];

    const optionsByKey = new Map<string, FilterHeaderOption>();
    for (let row = filterBounds.topLeft.row + 1; row <= filterBounds.bottomRight.row; row += 1) {
      const cell = sheet.cells[cellKey(row, menu.col)];
      const criterion = criterionForCell(cell);
      const key = getWorksheetFilterCriterionKey(criterion);
      const existing = optionsByKey.get(key);
      if (existing) {
        existing.count += 1;
        continue;
      }

      optionsByKey.set(key, {
        key,
        label: criterion.type === "blank"
          ? t("filterMenu.blanks")
          : resolveDisplayText(cell) || ("value" in criterion ? String(criterion.value) : t("filterMenu.blanks")),
        count: 1,
        criterion,
      });
    }

    return sortFilterOptions([...optionsByKey.values()]);
  }, [filterBounds, menu, resolveDisplayText, sheet?.cells, sheet?.filters, t]);

  if (!filterBounds || !sheet?.filters) {
    return null;
  }

  const activeCriterion = menu ? sheet.filters.criteria[menu.col] : undefined;

  return (
    <>
      <div
        data-testid="filter-header-overlay"
        className="pointer-events-none absolute inset-0 z-[35]"
      >
        {filterColumns.map((entry) => {
          const size = Math.min(18, Math.max(16, entry.height - 8));
          const left = Math.max(entry.left + 2, entry.left + entry.width - size - 4);
          const top = entry.top + Math.max(2, Math.round((entry.height - size) / 2));

          return (
            <button
              key={entry.col}
              type="button"
              data-testid={`filter-header-button-${entry.col}`}
              aria-label={t("filterMenu.columnButton", { label: entry.headerLabel })}
              className={`pointer-events-auto absolute flex items-center justify-center rounded-sm border shadow-sm ${
                entry.filtered
                  ? "border-blue-300 bg-blue-50 text-blue-700"
                  : "border-gray-300 bg-white/95 text-gray-500 hover:bg-gray-50"
              }`}
              style={{
                left: `${left}px`,
                top: `${top}px`,
                width: `${size}px`,
                height: `${size}px`,
              }}
              onPointerDown={(event) => event.stopPropagation()}
              onMouseDown={(event) => event.stopPropagation()}
              onClick={(event) => {
                event.stopPropagation();
                const rect = event.currentTarget.getBoundingClientRect();
                setMenu((current) => current?.col === entry.col
                  ? null
                  : {
                      col: entry.col,
                      x: rect.left,
                      y: rect.bottom + 4,
                      columnLabel: entry.headerLabel,
                    });
              }}
            >
              <span className="relative flex items-center justify-center">
                <FilterIcon />
                <span className="absolute -right-[6px] bottom-[-5px] rounded bg-white/85">
                  <ChevronDownIcon className={entry.filtered ? "text-blue-600" : "text-gray-400"} />
                </span>
              </span>
            </button>
          );
        })}
      </div>
      {menu ? (
        <FilterHeaderMenu
          key={menu.col}
          x={menu.x}
          y={menu.y}
          columnLabel={menu.columnLabel}
          options={menuOptions}
          activeCriterion={activeCriterion}
          onSortAscending={() => useSpreadsheetStore.getState().sortFilterRangeByColumn(menu.col, "asc")}
          onSortDescending={() => useSpreadsheetStore.getState().sortFilterRangeByColumn(menu.col, "desc")}
          onApplyCriterion={(criterion) => {
            if (criterion) {
              useSpreadsheetStore.getState().setFilterColumnCriterion(menu.col, criterion);
            } else {
              useSpreadsheetStore.getState().clearFilterColumn(menu.col);
            }
          }}
          onClearFilter={() => {
            useSpreadsheetStore.getState().clearFilterColumn(menu.col);
          }}
          onClose={() => setMenu(null)}
        />
      ) : null}
    </>
  );
});
