import { memo, useEffect, useMemo, useState } from "react";
import { getCellLayoutRect, type GridLayoutMetrics, type GridWindow } from "./spreadsheet-ui-layout";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { FilterIcon } from "./icons";
import { FilterHeaderMenu } from "./FilterHeaderMenu";
import type { FilterCellDisplayResolver } from "./spreadsheet-ui-session";
import { useUiStrings } from "./ui-i18n";

interface FilterHeaderOverlayProps {
  layout: GridLayoutMetrics;
  visibleWindow: GridWindow;
  resolveDisplayText: FilterCellDisplayResolver;
}

interface FilterHeaderMenuState {
  col: number;
  x: number;
  y: number;
  columnLabel: string;
  trigger: HTMLButtonElement | null;
}

export const FilterHeaderOverlay = memo(function FilterHeaderOverlay({
  layout,
  visibleWindow,
  resolveDisplayText,
}: FilterHeaderOverlayProps) {
  const activeSheet = useSpreadsheetStore((s) => s.sheets[s.activeSheetId]);
  const { t } = useUiStrings();
  const [menu, setMenu] = useState<FilterHeaderMenuState | null>(null);
  const blanksLabel = t("filterMenu.blanks");

  const filterHeaderModel = useMemo(
    () => useSpreadsheetStore.getState().getFilterHeaderModel(
      visibleWindow.colStart,
      visibleWindow.colEnd,
      resolveDisplayText,
    ),
    [
      activeSheet,
      resolveDisplayText,
      visibleWindow.colEnd,
      visibleWindow.colStart,
    ],
  );
  const filterBounds = filterHeaderModel?.bounds ?? null;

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
    if (!filterHeaderModel) return [];

    return filterHeaderModel.columns.flatMap((column): Array<{
      col: number;
      left: number;
      top: number;
      width: number;
      height: number;
      headerLabel: string;
      filtered: boolean;
    }> => {
      const rect = getCellLayoutRect(layout, {
        row: filterHeaderModel.bounds.topLeft.row,
        col: column.col,
      });
      if (!rect || rect.width <= 0 || rect.height <= 0) return [];

      return [{
        col: column.col,
        left: rect.left,
        top: rect.top,
        width: rect.width,
        height: rect.height,
        headerLabel: column.headerLabel,
        filtered: column.filtered,
      }];
    });
  }, [filterHeaderModel, layout]);

  const menuModel = useMemo(
    () => menu
      ? useSpreadsheetStore.getState().getFilterHeaderMenuModel(
          menu.col,
          resolveDisplayText,
          blanksLabel,
        )
      : null,
    [activeSheet, blanksLabel, menu, resolveDisplayText],
  );

  if (!filterHeaderModel) {
    return null;
  }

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
              data-filtered={entry.filtered ? "true" : "false"}
              aria-label={t("filterMenu.columnButton", { label: entry.headerLabel })}
              aria-haspopup="dialog"
              aria-expanded={menu?.col === entry.col}
              aria-controls={menu?.col === entry.col ? "filter-header-menu" : undefined}
              className={`pointer-events-auto absolute flex items-center justify-center rounded-sm transition ${
                entry.filtered
                  ? "text-blue-700"
                  : "text-gray-500 hover:text-gray-700"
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
                      trigger: event.currentTarget,
                    });
              }}
            >
              <FilterIcon />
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
          options={menuModel?.options ?? []}
          sortColorOptions={menuModel?.sortColorOptions ?? []}
          filterColorOptions={menuModel?.filterColorOptions ?? []}
          columnValueType={menuModel?.columnValueType ?? "text"}
          activeCriterion={menuModel?.activeCriterion}
          activeSort={menuModel?.activeSort}
          onSortAscending={() => useSpreadsheetStore.getState().sortFilterRangeByColumn(menu.col, "asc")}
          onSortDescending={() => useSpreadsheetStore.getState().sortFilterRangeByColumn(menu.col, "desc")}
          onSortByColor={(target, color) => useSpreadsheetStore.getState().sortFilterRangeByColor(menu.col, target, color)}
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
          onReturnFocus={() => menu.trigger?.focus()}
        />
      ) : null}
    </>
  );
});
