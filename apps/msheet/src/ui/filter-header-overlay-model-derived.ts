import type {
  FilterCellDisplayResolver,
  FilterHeaderMenuModel,
  FilterHeaderModel,
  WorksheetColorTarget,
  WorksheetFilterCriterion,
} from "./spreadsheet-ui-session";

export interface FilterHeaderMenuState {
  col: number;
  x: number;
  y: number;
  columnLabel: string;
  trigger: HTMLButtonElement | null;
}

interface FilterHeaderModelInput {
  colEnd: number;
  colStart: number;
  resolveDisplayText: FilterCellDisplayResolver;
  getFilterHeaderModel: (
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText: FilterCellDisplayResolver,
  ) => FilterHeaderModel | null;
}

interface FilterHeaderMenuModelInput {
  blanksLabel: string;
  menuColumn: number | null;
  resolveDisplayText: FilterCellDisplayResolver;
  getFilterHeaderMenuModel: (
    col: number,
    resolveDisplayText: FilterCellDisplayResolver,
    blanksLabel: string,
  ) => FilterHeaderMenuModel | null;
}

interface FilterHeaderMenuActionsInput {
  menuColumn: number | null;
  clearFilterColumn: (col: number) => boolean;
  setFilterColumnCriterion: (col: number, criterion: WorksheetFilterCriterion) => boolean;
  sortFilterRangeByColor: (
    col: number,
    target: WorksheetColorTarget,
    color?: string,
  ) => boolean;
  sortFilterRangeByColumn: (col: number, order: "asc" | "desc") => boolean;
}

export interface FilterHeaderMenuActions {
  onApplyCriterion: (criterion: WorksheetFilterCriterion | null) => void;
  onClearFilter: () => void;
  onSortAscending: () => boolean;
  onSortByColor: (target: WorksheetColorTarget, color?: string) => boolean;
  onSortDescending: () => boolean;
}

export function getFilterHeaderMenuColumn(menu: FilterHeaderMenuState | null): number | null {
  return menu?.col ?? null;
}

export function getFilterHeaderOverlayHeaderModel({
  colEnd,
  colStart,
  resolveDisplayText,
  getFilterHeaderModel,
}: FilterHeaderModelInput): FilterHeaderModel | null {
  return getFilterHeaderModel(
    colStart,
    colEnd,
    resolveDisplayText,
  );
}

export function getFilterHeaderOverlayMenuModel({
  blanksLabel,
  menuColumn,
  resolveDisplayText,
  getFilterHeaderMenuModel,
}: FilterHeaderMenuModelInput): FilterHeaderMenuModel | null {
  if (menuColumn === null) return null;

  return getFilterHeaderMenuModel(
    menuColumn,
    resolveDisplayText,
    blanksLabel,
  );
}

export function createFilterHeaderMenuActions({
  menuColumn,
  clearFilterColumn,
  setFilterColumnCriterion,
  sortFilterRangeByColor,
  sortFilterRangeByColumn,
}: FilterHeaderMenuActionsInput): FilterHeaderMenuActions {
  return {
    onApplyCriterion: (criterion) => {
      if (menuColumn === null) return;

      if (criterion) {
        setFilterColumnCriterion(menuColumn, criterion);
        return;
      }

      clearFilterColumn(menuColumn);
    },
    onClearFilter: () => {
      if (menuColumn === null) return;
      clearFilterColumn(menuColumn);
    },
    onSortAscending: () => (
      menuColumn !== null
        ? sortFilterRangeByColumn(menuColumn, "asc")
        : false
    ),
    onSortByColor: (target, color) => (
      menuColumn !== null
        ? sortFilterRangeByColor(menuColumn, target, color)
        : false
    ),
    onSortDescending: () => (
      menuColumn !== null
        ? sortFilterRangeByColumn(menuColumn, "desc")
        : false
    ),
  };
}
