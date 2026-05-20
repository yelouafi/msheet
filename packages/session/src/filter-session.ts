import type { RectBounds } from "@msheet/core/bounds";
import type {
  WorksheetColorTarget,
  WorksheetFilterCriterion,
  WorksheetFilterTarget,
} from "@msheet/core/types";
import type {
  FilterCellDisplayResolver,
  FilterColumnValueType,
  FilterHeaderColorOption,
  FilterHeaderMenuCommand,
  FilterHeaderMenuModel,
  FilterHeaderModel,
  FilterHeaderOption,
  FilterMenuConditionDraft,
  FilterMenuConditionOperator,
  FilterMenuConditionOperatorKey,
  FilterMenuDraftInput,
  FilterMenuDraftState,
} from "./filter-menu";
export interface SpreadsheetFilterHeaderMenuSource {
  target: WorksheetFilterTarget;
  col: number;
}

export type SpreadsheetToolbarFilterCommand =
  | {
      kind: "clearRangeFilters";
    }
  | {
      kind: "createRangeFilterFromSelection";
    };

export type SpreadsheetFilterSessionCommand =
  | FilterHeaderMenuCommand
  | SpreadsheetToolbarFilterCommand;

export interface FilterSessionContext {
  applyFilterTarget(
    target: WorksheetFilterTarget,
    bounds: RectBounds,
    criteria: Record<number, WorksheetFilterCriterion>,
  ): boolean;
  applyRangeFilter(
    bounds: RectBounds,
    criteria: Record<number, WorksheetFilterCriterion>,
  ): boolean;
  areCriteriaEqual(
    left: WorksheetFilterCriterion | null | undefined,
    right: WorksheetFilterCriterion | null | undefined,
  ): boolean;
  buildMenuCriterion(
    draft: FilterMenuDraftInput,
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
  ): WorksheetFilterCriterion | null | undefined;
  canClearRangeFilters(): boolean;
  canCreateRangeFilter(): boolean;
  canFilterBySelectedCellValue(): boolean;
  clearActiveHeaderMenuSource(): void;
  clearFilterColumn(col: number): boolean;
  clearFilterTarget(target: WorksheetFilterTarget): boolean;
  clearFilterTargetColumn(target: WorksheetFilterTarget, col: number): boolean;
  clearRangeFilters(): boolean;
  createRangeFilterFromSelection(): boolean;
  dispatchHeaderMenuCommand(command: unknown): boolean;
  dispatchToolbarCommand(command: unknown): boolean;
  executeHeaderMenuCommand(command: FilterHeaderMenuCommand): boolean;
  executeToolbarCommand(command: SpreadsheetToolbarFilterCommand): boolean;
  filterBySelectedCellValue(): boolean;
  filterConditionOperatorNeedsValue(operator: FilterMenuConditionOperatorKey): boolean;
  getActiveHeaderMenuSource(): SpreadsheetFilterHeaderMenuSource | null;
  getConditionOperators(columnValueType: FilterColumnValueType): FilterMenuConditionOperator[];
  getDefaultConditionValueOperator(
    columnValueType: FilterColumnValueType,
  ): FilterMenuConditionOperator;
  getDefaultMenuSelectedKeys(options: FilterHeaderOption[]): Set<string>;
  getHeaderMenuModel(
    col: number,
    resolveDisplayText?: FilterCellDisplayResolver,
    blanksLabel?: string,
  ): FilterHeaderMenuModel | null;
  getHeaderModel(
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText?: FilterCellDisplayResolver,
  ): FilterHeaderModel | null;
  getHeaderModels(
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText?: FilterCellDisplayResolver,
  ): FilterHeaderModel[];
  getInitialMenuDraftState(
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
    activeCriterion?: WorksheetFilterCriterion,
  ): FilterMenuDraftState;
  getTargetHeaderMenuModel(
    target: WorksheetFilterTarget,
    col: number,
    resolveDisplayText?: FilterCellDisplayResolver,
    blanksLabel?: string,
  ): FilterHeaderMenuModel | null;
  isConditionReady(draft: FilterMenuConditionDraft): boolean;
  isHeaderMenuCommand(command: unknown): command is FilterHeaderMenuCommand;
  isToolbarCommand(command: unknown): command is SpreadsheetToolbarFilterCommand;
  reapplyFilterTarget(target: WorksheetFilterTarget): boolean;
  reapplyRangeFilters(): boolean;
  setActiveHeaderMenuSource(source: SpreadsheetFilterHeaderMenuSource | null): void;
  setFilterColumnCriterion(col: number, criterion: WorksheetFilterCriterion): boolean;
  setFilterTargetColumnCriterion(
    target: WorksheetFilterTarget,
    col: number,
    criterion: WorksheetFilterCriterion,
  ): boolean;
  sortFilterRangeByColor(
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean;
  sortFilterRangeByColumn(sortCol: number, order?: "asc" | "desc"): boolean;
  sortFilterTargetByColor(
    filterTarget: WorksheetFilterTarget,
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean;
  sortFilterTargetByColumn(
    target: WorksheetFilterTarget,
    sortCol: number,
    order?: "asc" | "desc",
  ): boolean;
  sortRangeByColor(
    bounds: RectBounds,
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean;
  sortRangeByColumn(bounds: RectBounds, sortCol: number, order?: "asc" | "desc"): boolean;
}

export interface SpreadsheetFilterSessionApi {
  applyFilterTarget(
    target: WorksheetFilterTarget,
    bounds: RectBounds,
    criteria: Record<number, WorksheetFilterCriterion>,
  ): boolean;
  applyRangeFilter(
    bounds: RectBounds,
    criteria: Record<number, WorksheetFilterCriterion>,
  ): boolean;
  areCriteriaEqual(
    left: WorksheetFilterCriterion | null | undefined,
    right: WorksheetFilterCriterion | null | undefined,
  ): boolean;
  buildMenuCriterion(
    draft: FilterMenuDraftInput,
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
  ): WorksheetFilterCriterion | null | undefined;
  canClearRangeFilters(): boolean;
  canCreateRangeFilter(): boolean;
  canFilterBySelectedCellValue(): boolean;
  clearActiveHeaderMenuSource(): void;
  clearFilterColumn(col: number): boolean;
  clearFilterTarget(target: WorksheetFilterTarget): boolean;
  clearFilterTargetColumn(target: WorksheetFilterTarget, col: number): boolean;
  clearRangeFilters(): boolean;
  createRangeFilterFromSelection(): boolean;
  dispatch(command: unknown): boolean;
  dispatchHeaderMenuCommand(command: unknown): boolean;
  dispatchToolbarCommand(command: unknown): boolean;
  execute(command: SpreadsheetFilterSessionCommand): boolean;
  executeHeaderMenuCommand(command: FilterHeaderMenuCommand): boolean;
  executeToolbarCommand(command: SpreadsheetToolbarFilterCommand): boolean;
  filterBySelectedCellValue(): boolean;
  filterConditionOperatorNeedsValue(operator: FilterMenuConditionOperatorKey): boolean;
  getActiveHeaderMenuSource(): SpreadsheetFilterHeaderMenuSource | null;
  getConditionOperators(columnValueType: FilterColumnValueType): FilterMenuConditionOperator[];
  getDefaultConditionValueOperator(
    columnValueType: FilterColumnValueType,
  ): FilterMenuConditionOperator;
  getDefaultMenuSelectedKeys(options: FilterHeaderOption[]): Set<string>;
  getHeaderMenuModel(
    col: number,
    resolveDisplayText?: FilterCellDisplayResolver,
    blanksLabel?: string,
  ): FilterHeaderMenuModel | null;
  getHeaderModel(
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText?: FilterCellDisplayResolver,
  ): FilterHeaderModel | null;
  getHeaderModels(
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText?: FilterCellDisplayResolver,
  ): FilterHeaderModel[];
  getInitialMenuDraftState(
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
    activeCriterion?: WorksheetFilterCriterion,
  ): FilterMenuDraftState;
  getTargetHeaderMenuModel(
    target: WorksheetFilterTarget,
    col: number,
    resolveDisplayText?: FilterCellDisplayResolver,
    blanksLabel?: string,
  ): FilterHeaderMenuModel | null;
  isConditionReady(draft: FilterMenuConditionDraft): boolean;
  reapplyFilterTarget(target: WorksheetFilterTarget): boolean;
  reapplyRangeFilters(): boolean;
  setActiveHeaderMenuSource(source: SpreadsheetFilterHeaderMenuSource | null): void;
  setFilterColumnCriterion(col: number, criterion: WorksheetFilterCriterion): boolean;
  setFilterTargetColumnCriterion(
    target: WorksheetFilterTarget,
    col: number,
    criterion: WorksheetFilterCriterion,
  ): boolean;
  sortFilterRangeByColor(
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean;
  sortFilterRangeByColumn(sortCol: number, order?: "asc" | "desc"): boolean;
  sortFilterTargetByColor(
    filterTarget: WorksheetFilterTarget,
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean;
  sortFilterTargetByColumn(
    target: WorksheetFilterTarget,
    sortCol: number,
    order?: "asc" | "desc",
  ): boolean;
  sortRangeByColor(
    bounds: RectBounds,
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean;
  sortRangeByColumn(bounds: RectBounds, sortCol: number, order?: "asc" | "desc"): boolean;
}

export class FilterSessionFacet implements SpreadsheetFilterSessionApi {
  constructor(private readonly context: FilterSessionContext) {}

  applyFilterTarget(
    target: WorksheetFilterTarget,
    bounds: RectBounds,
    criteria: Record<number, WorksheetFilterCriterion>,
  ): boolean {
    return this.context.applyFilterTarget(target, bounds, criteria);
  }

  applyRangeFilter(
    bounds: RectBounds,
    criteria: Record<number, WorksheetFilterCriterion>,
  ): boolean {
    return this.context.applyRangeFilter(bounds, criteria);
  }

  areCriteriaEqual(
    left: WorksheetFilterCriterion | null | undefined,
    right: WorksheetFilterCriterion | null | undefined,
  ): boolean {
    return this.context.areCriteriaEqual(left, right);
  }

  buildMenuCriterion(
    draft: FilterMenuDraftInput,
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
  ): WorksheetFilterCriterion | null | undefined {
    return this.context.buildMenuCriterion(draft, options, filterColorOptions, columnValueType);
  }

  canClearRangeFilters(): boolean {
    return this.context.canClearRangeFilters();
  }

  canCreateRangeFilter(): boolean {
    return this.context.canCreateRangeFilter();
  }

  canFilterBySelectedCellValue(): boolean {
    return this.context.canFilterBySelectedCellValue();
  }

  clearActiveHeaderMenuSource(): void {
    this.context.clearActiveHeaderMenuSource();
  }

  clearFilterColumn(col: number): boolean {
    return this.context.clearFilterColumn(col);
  }

  clearFilterTarget(target: WorksheetFilterTarget): boolean {
    return this.context.clearFilterTarget(target);
  }

  clearFilterTargetColumn(target: WorksheetFilterTarget, col: number): boolean {
    return this.context.clearFilterTargetColumn(target, col);
  }

  clearRangeFilters(): boolean {
    return this.context.clearRangeFilters();
  }

  createRangeFilterFromSelection(): boolean {
    return this.context.createRangeFilterFromSelection();
  }

  execute(command: SpreadsheetFilterSessionCommand): boolean {
    if (this.context.isHeaderMenuCommand(command)) {
      return this.executeHeaderMenuCommand(command);
    }
    return this.executeToolbarCommand(command);
  }

  dispatch(command: unknown): boolean {
    if (this.context.isHeaderMenuCommand(command)) {
      return this.dispatchHeaderMenuCommand(command);
    }
    if (this.context.isToolbarCommand(command)) {
      return this.dispatchToolbarCommand(command);
    }
    return false;
  }

  executeHeaderMenuCommand(command: FilterHeaderMenuCommand): boolean {
    return this.context.executeHeaderMenuCommand(command);
  }

  dispatchHeaderMenuCommand(command: unknown): boolean {
    return this.context.dispatchHeaderMenuCommand(command);
  }

  executeToolbarCommand(command: SpreadsheetToolbarFilterCommand): boolean {
    return this.context.executeToolbarCommand(command);
  }

  dispatchToolbarCommand(command: unknown): boolean {
    return this.context.dispatchToolbarCommand(command);
  }

  filterBySelectedCellValue(): boolean {
    return this.context.filterBySelectedCellValue();
  }

  filterConditionOperatorNeedsValue(operator: FilterMenuConditionOperatorKey): boolean {
    return this.context.filterConditionOperatorNeedsValue(operator);
  }

  getActiveHeaderMenuSource(): SpreadsheetFilterHeaderMenuSource | null {
    return this.context.getActiveHeaderMenuSource();
  }

  getConditionOperators(columnValueType: FilterColumnValueType): FilterMenuConditionOperator[] {
    return this.context.getConditionOperators(columnValueType);
  }

  getDefaultConditionValueOperator(
    columnValueType: FilterColumnValueType,
  ): FilterMenuConditionOperator {
    return this.context.getDefaultConditionValueOperator(columnValueType);
  }

  getDefaultMenuSelectedKeys(options: FilterHeaderOption[]): Set<string> {
    return this.context.getDefaultMenuSelectedKeys(options);
  }

  getHeaderMenuModel(
    col: number,
    resolveDisplayText?: FilterCellDisplayResolver,
    blanksLabel?: string,
  ): FilterHeaderMenuModel | null {
    return this.context.getHeaderMenuModel(col, resolveDisplayText, blanksLabel);
  }

  getHeaderModel(
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText?: FilterCellDisplayResolver,
  ): FilterHeaderModel | null {
    return this.context.getHeaderModel(visibleColStart, visibleColEnd, resolveDisplayText);
  }

  getHeaderModels(
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText?: FilterCellDisplayResolver,
  ): FilterHeaderModel[] {
    return this.context.getHeaderModels(visibleColStart, visibleColEnd, resolveDisplayText);
  }

  getInitialMenuDraftState(
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
    activeCriterion?: WorksheetFilterCriterion,
  ): FilterMenuDraftState {
    return this.context.getInitialMenuDraftState(
      options,
      filterColorOptions,
      columnValueType,
      activeCriterion,
    );
  }

  getTargetHeaderMenuModel(
    target: WorksheetFilterTarget,
    col: number,
    resolveDisplayText?: FilterCellDisplayResolver,
    blanksLabel?: string,
  ): FilterHeaderMenuModel | null {
    return this.context.getTargetHeaderMenuModel(
      target,
      col,
      resolveDisplayText,
      blanksLabel,
    );
  }

  isConditionReady(draft: FilterMenuConditionDraft): boolean {
    return this.context.isConditionReady(draft);
  }

  reapplyFilterTarget(target: WorksheetFilterTarget): boolean {
    return this.context.reapplyFilterTarget(target);
  }

  reapplyRangeFilters(): boolean {
    return this.context.reapplyRangeFilters();
  }

  setActiveHeaderMenuSource(source: SpreadsheetFilterHeaderMenuSource | null): void {
    this.context.setActiveHeaderMenuSource(source);
  }

  setFilterColumnCriterion(col: number, criterion: WorksheetFilterCriterion): boolean {
    return this.context.setFilterColumnCriterion(col, criterion);
  }

  setFilterTargetColumnCriterion(
    target: WorksheetFilterTarget,
    col: number,
    criterion: WorksheetFilterCriterion,
  ): boolean {
    return this.context.setFilterTargetColumnCriterion(target, col, criterion);
  }

  sortFilterRangeByColor(
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean {
    return this.context.sortFilterRangeByColor(sortCol, target, color);
  }

  sortFilterRangeByColumn(sortCol: number, order?: "asc" | "desc"): boolean {
    return this.context.sortFilterRangeByColumn(sortCol, order);
  }

  sortFilterTargetByColor(
    filterTarget: WorksheetFilterTarget,
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean {
    return this.context.sortFilterTargetByColor(filterTarget, sortCol, target, color);
  }

  sortFilterTargetByColumn(
    target: WorksheetFilterTarget,
    sortCol: number,
    order?: "asc" | "desc",
  ): boolean {
    return this.context.sortFilterTargetByColumn(target, sortCol, order);
  }

  sortRangeByColor(
    bounds: RectBounds,
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean {
    return this.context.sortRangeByColor(bounds, sortCol, target, color);
  }

  sortRangeByColumn(bounds: RectBounds, sortCol: number, order?: "asc" | "desc"): boolean {
    return this.context.sortRangeByColumn(bounds, sortCol, order);
  }
}
