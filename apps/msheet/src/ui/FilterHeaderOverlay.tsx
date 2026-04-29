import { memo, useEffect, useMemo, useState } from "react";
import { cellKey, colToLetter } from "@msheet/engine/core/cell-address";
import type { CellData, Worksheet, WorksheetFilterCriterion } from "@msheet/engine/core/types";
import {
  criterionForCell,
  getCellColorValue,
  getWorksheetFilterCriterionKey,
} from "@msheet/engine/filters";
import { getCellLayoutRect, type GridLayoutMetrics, type GridWindow } from "@msheet/engine/layout";
import { normalizeBounds, type RectBounds } from "@msheet/engine/merge-model";
import { isNumericValue } from "@msheet/engine/numeric";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { FilterIcon } from "./icons";
import {
  FilterHeaderMenu,
  type FilterColumnValueType,
  type FilterHeaderColorOption,
  type FilterHeaderOption,
} from "./FilterHeaderMenu";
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
  trigger: HTMLButtonElement | null;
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

function sortColorOptions(options: FilterHeaderColorOption[]): FilterHeaderColorOption[] {
  return [...options].sort((left, right) => {
    if (left.target !== right.target) {
      return left.target === "bgColor" ? -1 : 1;
    }
    return (left.color ?? "").localeCompare(right.color ?? "");
  });
}

function inferTypeFromCriterion(criterion: WorksheetFilterCriterion | undefined): FilterColumnValueType | null {
  if (!criterion) return null;

  switch (criterion.type) {
    case "dateEquals":
    case "dateNotEquals":
    case "dateBefore":
    case "dateOnOrBefore":
    case "dateAfter":
    case "dateOnOrAfter":
      return "date";
    case "greaterThan":
    case "greaterThanOrEqual":
    case "lessThan":
    case "lessThanOrEqual":
      return "number";
    case "equals":
    case "notEquals":
      if (typeof criterion.value === "number") return "number";
      if (typeof criterion.value === "boolean") return "boolean";
      return "text";
    case "oneOf": {
      if (criterion.values.length === 0) return null;
      const valueKinds = new Set(criterion.values.map((value) => typeof value));
      if (valueKinds.size !== 1) return "text";
      if (valueKinds.has("number")) return "number";
      if (valueKinds.has("boolean")) return "boolean";
      return "text";
    }
    case "compound": {
      const childTypes = criterion.criteria
        .map((child) => inferTypeFromCriterion(child))
        .filter((value): value is FilterColumnValueType => value !== null);
      if (childTypes.length === 0) return null;
      if (childTypes.every((type) => type === "date")) return "date";
      if (childTypes.every((type) => type === "number")) return "number";
      if (childTypes.every((type) => type === "boolean")) return "boolean";
      return "text";
    }
    case "blank":
    case "nonBlank":
    case "color":
      return null;
    case "beginsWith":
    case "notBeginsWith":
    case "endsWith":
    case "notEndsWith":
    case "contains":
    case "notContains":
      return "text";
  }
}

function isNumericCellValue(cell: CellData | undefined): boolean {
  const value = cell?.value ?? null;
  return typeof value === "number" || isNumericValue(value);
}

function isDateCell(cell: CellData | undefined): boolean {
  return (
    cell?.source?.kind === "temporal"
    && cell.source.temporalKind !== "time"
    && isNumericCellValue(cell)
  );
}

function inferColumnValueTypeFromCells(
  sheet: Worksheet | undefined,
  bounds: RectBounds | null,
  col: number | undefined,
): FilterColumnValueType | null {
  if (!sheet || !bounds || col === undefined) return null;

  let dateCount = 0;
  let numberCount = 0;
  let booleanCount = 0;
  let textCount = 0;

  for (let row = bounds.topLeft.row + 1; row <= bounds.bottomRight.row; row += 1) {
    const cell = sheet.cells[cellKey(row, col)];
    const value = cell?.value ?? null;
    if (value === null || value === "") continue;

    if (isDateCell(cell)) {
      dateCount += 1;
    } else if (typeof value === "boolean") {
      booleanCount += 1;
    } else if (isNumericCellValue(cell)) {
      numberCount += 1;
    } else {
      textCount += 1;
    }
  }

  if (dateCount > 0 && numberCount === 0 && booleanCount === 0 && textCount === 0) {
    return "date";
  }
  if (numberCount > 0 && dateCount === 0 && booleanCount === 0 && textCount === 0) {
    return "number";
  }
  if (booleanCount > 0 && dateCount === 0 && numberCount === 0 && textCount === 0) {
    return "boolean";
  }
  return null;
}

function inferColumnValueType(
  sheet: Worksheet | undefined,
  bounds: RectBounds | null,
  col: number | undefined,
  options: FilterHeaderOption[],
  activeCriterion: WorksheetFilterCriterion | undefined,
): FilterColumnValueType {
  const cellType = inferColumnValueTypeFromCells(sheet, bounds, col);
  if (cellType) {
    return cellType;
  }

  const criterionType = inferTypeFromCriterion(activeCriterion);
  if (criterionType) {
    return criterionType;
  }

  let numberCount = 0;
  let booleanCount = 0;
  let textCount = 0;

  for (const option of options) {
    if (option.criterion.type !== "equals") continue;
    if (typeof option.criterion.value === "number") {
      numberCount += option.count;
    } else if (typeof option.criterion.value === "boolean") {
      booleanCount += option.count;
    } else {
      textCount += option.count;
    }
  }

  if (numberCount > 0 && textCount === 0 && booleanCount === 0) {
    return "number";
  }
  if (booleanCount > 0 && textCount === 0 && numberCount === 0) {
    return "boolean";
  }
  return "text";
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

  const activeCriterion = menu ? sheet?.filters?.criteria[menu.col] : undefined;
  const activeSort = menu && sheet?.filters?.sort?.col === menu.col
    ? sheet.filters.sort
    : undefined;
  const columnValueType = useMemo(
    () => inferColumnValueType(sheet, filterBounds, menu?.col, menuOptions, activeCriterion),
    [activeCriterion, filterBounds, menu?.col, menuOptions, sheet],
  );

  const menuColorOptions = useMemo(() => {
    if (!sheet?.filters || !filterBounds || !menu) {
      return [];
    }

    const optionsByKey = new Map<string, FilterHeaderColorOption>();

    for (let row = filterBounds.topLeft.row + 1; row <= filterBounds.bottomRight.row; row += 1) {
      const cell = sheet.cells[cellKey(row, menu.col)];
      (["bgColor", "textColor"] as const).forEach((target) => {
        const color = getCellColorValue(cell, target);
        if (!color) return;
        const key = `${target}:${color}`;
        if (!optionsByKey.has(key)) {
          optionsByKey.set(key, {
            key,
            target,
            color,
          });
        }
      });
    }

    if (activeCriterion?.type === "color") {
      const color = activeCriterion.color?.toLowerCase();
      if (!color) {
        return sortColorOptions([...optionsByKey.values()]);
      }
      const key = `${activeCriterion.target}:${color}`;
      if (!optionsByKey.has(key)) {
        optionsByKey.set(key, {
          key,
          target: activeCriterion.target,
          color,
        });
      }
    }

    return sortColorOptions([...optionsByKey.values()]);
  }, [activeCriterion, filterBounds, menu, sheet?.cells, sheet?.filters]);

  if (!filterBounds || !sheet?.filters) {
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
          options={menuOptions}
          sortColorOptions={menuColorOptions}
          filterColorOptions={menuColorOptions}
          columnValueType={columnValueType}
          activeCriterion={activeCriterion}
          activeSort={activeSort}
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
