import type {
  FilterCellDisplayResolver,
  FilterHeaderMenuModel,
  FilterHeaderModel,
  WorksheetColorTarget,
  WorksheetFilterCriterion,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";

export interface FilterHeaderMenuState {
  target: WorksheetFilterTarget;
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
  menuTarget: WorksheetFilterTarget | null;
  resolveDisplayText: FilterCellDisplayResolver;
  getFilterHeaderMenuModel: (
    target: WorksheetFilterTarget,
    col: number,
    resolveDisplayText: FilterCellDisplayResolver,
    blanksLabel: string,
  ) => FilterHeaderMenuModel | null;
}

interface FilterHeaderMenuActionsInput {
  menuColumn: number | null;
  menuTarget: WorksheetFilterTarget | null;
  clearFilterTargetColumn: (target: WorksheetFilterTarget, col: number) => boolean;
  setFilterTargetColumnCriterion: (
    target: WorksheetFilterTarget,
    col: number,
    criterion: WorksheetFilterCriterion,
  ) => boolean;
  sortFilterTargetByColor: (
    filterTarget: WorksheetFilterTarget,
    col: number,
    target: WorksheetColorTarget,
    color?: string,
  ) => boolean;
  sortFilterTargetByColumn: (
    target: WorksheetFilterTarget,
    col: number,
    order: "asc" | "desc",
  ) => boolean;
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

export function getFilterHeaderMenuTarget(menu: FilterHeaderMenuState | null): WorksheetFilterTarget | null {
  return menu?.target ?? null;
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
  menuTarget,
  resolveDisplayText,
  getFilterHeaderMenuModel,
}: FilterHeaderMenuModelInput): FilterHeaderMenuModel | null {
  if (menuColumn === null || !menuTarget) return null;

  return getFilterHeaderMenuModel(
    menuTarget,
    menuColumn,
    resolveDisplayText,
    blanksLabel,
  );
}

export function createFilterHeaderMenuActions({
  menuColumn,
  menuTarget,
  clearFilterTargetColumn,
  setFilterTargetColumnCriterion,
  sortFilterTargetByColor,
  sortFilterTargetByColumn,
}: FilterHeaderMenuActionsInput): FilterHeaderMenuActions {
  return {
    onApplyCriterion: (criterion) => {
      if (menuColumn === null || !menuTarget) return;

      if (criterion) {
        setFilterTargetColumnCriterion(menuTarget, menuColumn, criterion);
        return;
      }

      clearFilterTargetColumn(menuTarget, menuColumn);
    },
    onClearFilter: () => {
      if (menuColumn === null || !menuTarget) return;
      clearFilterTargetColumn(menuTarget, menuColumn);
    },
    onSortAscending: () => (
      menuColumn !== null && menuTarget
        ? sortFilterTargetByColumn(menuTarget, menuColumn, "asc")
        : false
    ),
    onSortByColor: (target, color) => (
      menuColumn !== null && menuTarget
        ? sortFilterTargetByColor(menuTarget, menuColumn, target, color)
        : false
    ),
    onSortDescending: () => (
      menuColumn !== null && menuTarget
        ? sortFilterTargetByColumn(menuTarget, menuColumn, "desc")
        : false
    ),
  };
}
