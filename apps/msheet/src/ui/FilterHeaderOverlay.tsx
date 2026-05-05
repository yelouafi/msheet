import { memo, useEffect, useMemo, useState } from "react";
import { getCellLayoutRect, type GridLayoutMetrics, type GridWindow } from "./spreadsheet-ui-layout";
import { FilterIcon } from "./icons";
import { FilterHeaderMenu } from "./FilterHeaderMenu";
import type { FilterCellDisplayResolver } from "./spreadsheet-ui-session";
import { useUiStrings } from "./ui-i18n";
import {
  useFilterHeaderOverlayModel,
  type FilterHeaderMenuState,
} from "./use-filter-header-overlay-model";

interface FilterHeaderOverlayProps {
  layout: GridLayoutMetrics;
  visibleWindow: GridWindow;
  resolveDisplayText: FilterCellDisplayResolver;
}

export const FilterHeaderOverlay = memo(function FilterHeaderOverlay({
  layout,
  visibleWindow,
  resolveDisplayText,
}: FilterHeaderOverlayProps) {
  const { t } = useUiStrings();
  const [menu, setMenu] = useState<FilterHeaderMenuState | null>(null);
  const blanksLabel = t("filterMenu.blanks");
  const {
    filterHeaderModel,
    menuModel,
    filterMenuActions,
  } = useFilterHeaderOverlayModel({
    colStart: visibleWindow.colStart,
    colEnd: visibleWindow.colEnd,
    resolveDisplayText,
    blanksLabel,
    menu,
  });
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

  const returnFocusToMenuTrigger = () => {
    const currentTrigger = typeof document === "undefined" || !menu
      ? null
      : document.querySelector<HTMLButtonElement>(`[data-testid="filter-header-button-${menu.col}"]`);
    (currentTrigger ?? menu?.trigger)?.focus();
  };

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
          {...filterMenuActions}
          onClose={() => setMenu(null)}
          onReturnFocus={returnFocusToMenuTrigger}
        />
      ) : null}
    </>
  );
});
