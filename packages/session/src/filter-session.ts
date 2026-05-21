import type { RectBounds } from "@msheet/core/bounds";
import type {
  CellCoord,
  SelectionState,
  WorksheetColorTarget,
  WorksheetFilterCriterion,
  WorksheetFilterTarget,
} from "@msheet/core/types";
import { worksheetFilterTargetsEqual } from "@msheet/core/worksheet-filters";
import {
  createCellDisplayResolver as createCellDisplayResolverForSettings,
} from "./cell-display";
import * as filterActions from "./filter-actions";
import {
  buildFilterHeaderMenuModelForRegion,
  buildFilterHeaderMenuModel,
  buildFilterHeaderModels,
  buildFilterHeaderModel,
} from "./filter-header-model";
import {
  areFilterCriteriaEqual as areWorksheetFilterCriteriaEqual,
  buildDefaultFilterMenuSelection,
  buildFilterMenuCriterionFromDraft,
  filterMenuConditionOperatorNeedsValue,
  getDefaultFilterMenuConditionValueOperator,
  getFilterMenuConditionOperators,
  getInitialFilterMenuDraftState as getInitialWorksheetFilterMenuDraftState,
  isFilterMenuConditionReady,
  type FilterCellDisplayResolver,
  type FilterColumnValueType,
  type FilterHeaderColorOption,
  type FilterHeaderMenuBaseModel,
  type FilterHeaderMenuCommand,
  type FilterHeaderMenuCommandModel,
  type FilterHeaderMenuDraftModel,
  type FilterHeaderMenuModel,
  type FilterHeaderModel,
  type FilterHeaderOption,
  type FilterMenuConditionDraft,
  type FilterMenuConditionOperator,
  type FilterMenuConditionOperatorKey,
  type FilterMenuConditionOperatorModel,
  type FilterMenuDraftInput,
  type FilterMenuDraftState,
} from "./filter-menu";
import type { SessionKernel } from "./session-kernel";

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

export interface FilterSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: SelectionState;
}

export type FilterSessionStatePatch = Partial<FilterSessionState>;

export interface FilterSessionContext
  extends SessionKernel<FilterSessionState, FilterSessionStatePatch> {
  notify(): void;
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
  private activeHeaderMenuSource: SpreadsheetFilterHeaderMenuSource | null = null;

  constructor(private readonly context: FilterSessionContext) {}

  applyFilterTarget(
    target: WorksheetFilterTarget,
    bounds: RectBounds,
    criteria: Record<number, WorksheetFilterCriterion>,
  ): boolean {
    return filterActions.applyFilterTarget(
      this.getActionContext(),
      target,
      bounds,
      criteria,
    );
  }

  applyRangeFilter(
    bounds: RectBounds,
    criteria: Record<number, WorksheetFilterCriterion>,
  ): boolean {
    return filterActions.applyRangeFilter(this.getActionContext(), bounds, criteria);
  }

  areCriteriaEqual(
    left: WorksheetFilterCriterion | null | undefined,
    right: WorksheetFilterCriterion | null | undefined,
  ): boolean {
    return areWorksheetFilterCriteriaEqual(left, right);
  }

  buildMenuCriterion(
    draft: FilterMenuDraftInput,
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
  ): WorksheetFilterCriterion | null | undefined {
    const settings = this.context.engine.getSettings();
    return buildFilterMenuCriterionFromDraft(
      draft,
      options,
      filterColorOptions,
      columnValueType,
      this.context.engine.getLocale(),
      settings.dateOrderPreference,
      settings.decimalSeparator,
      settings.thousandsSeparator,
    );
  }

  canClearRangeFilters(): boolean {
    return filterActions.canClearRangeFilters(this.getActionContext());
  }

  canCreateRangeFilter(): boolean {
    return filterActions.canCreateRangeFilter(this.getActionContext());
  }

  canFilterBySelectedCellValue(): boolean {
    return filterActions.canFilterBySelectedCellValue(this.getActionContext());
  }

  clearActiveHeaderMenuSource(): void {
    this.setActiveHeaderMenuSource(null);
  }

  clearFilterColumn(col: number): boolean {
    return filterActions.clearFilterColumn(this.getActionContext(), col);
  }

  clearFilterTarget(target: WorksheetFilterTarget): boolean {
    return filterActions.clearFilterTarget(this.getActionContext(), target);
  }

  clearFilterTargetColumn(target: WorksheetFilterTarget, col: number): boolean {
    return filterActions.clearFilterTargetColumn(
      this.getActionContext(),
      target,
      col,
    );
  }

  clearRangeFilters(): boolean {
    return filterActions.clearRangeFilters(this.getActionContext());
  }

  createRangeFilterFromSelection(): boolean {
    return filterActions.createRangeFilterFromSelection(this.getActionContext());
  }

  execute(command: SpreadsheetFilterSessionCommand): boolean {
    if (isFilterHeaderMenuCommand(command)) {
      return this.executeHeaderMenuCommand(command);
    }
    return this.executeToolbarCommand(command);
  }

  dispatch(command: unknown): boolean {
    if (isFilterHeaderMenuCommand(command)) {
      return this.dispatchHeaderMenuCommand(command);
    }
    if (isSpreadsheetToolbarFilterCommand(command)) {
      return this.dispatchToolbarCommand(command);
    }
    return false;
  }

  executeHeaderMenuCommand(command: FilterHeaderMenuCommand): boolean {
    switch (command.kind) {
      case "clearFilterColumn":
        return this.clearFilterTargetColumn(command.filterTarget, command.col);
      case "setFilterCriterion":
        return this.setFilterTargetColumnCriterion(
          command.filterTarget,
          command.col,
          command.criterion,
        );
      case "sortByColumn":
        return this.sortFilterTargetByColumn(
          command.filterTarget,
          command.col,
          command.order,
        );
      case "sortByColor":
        return this.sortFilterTargetByColor(
          command.filterTarget,
          command.col,
          command.colorTarget,
          command.color,
        );
    }
  }

  dispatchHeaderMenuCommand(command: unknown): boolean {
    if (!isFilterHeaderMenuCommand(command)) return false;

    const handled = this.executeHeaderMenuCommand(command);
    if (handled) {
      this.context.dismissClipboardOverlay();
    }
    return handled;
  }

  executeToolbarCommand(command: SpreadsheetToolbarFilterCommand): boolean {
    if (this.context.getState().editingCell) return false;

    switch (command.kind) {
      case "clearRangeFilters":
        return this.clearRangeFilters();
      case "createRangeFilterFromSelection":
        return this.createRangeFilterFromSelection();
    }
  }

  dispatchToolbarCommand(command: unknown): boolean {
    if (!isSpreadsheetToolbarFilterCommand(command)) return false;

    const changed = this.executeToolbarCommand(command);
    if (changed) {
      this.context.dismissClipboardOverlay();
    }
    return changed;
  }

  filterBySelectedCellValue(): boolean {
    return filterActions.filterBySelectedCellValue(this.getActionContext());
  }

  filterConditionOperatorNeedsValue(operator: FilterMenuConditionOperatorKey): boolean {
    return filterMenuConditionOperatorNeedsValue(operator);
  }

  getActiveHeaderMenuSource(): SpreadsheetFilterHeaderMenuSource | null {
    return this.activeHeaderMenuSource
      ? cloneFilterHeaderMenuSource(this.activeHeaderMenuSource)
      : null;
  }

  getConditionOperators(columnValueType: FilterColumnValueType): FilterMenuConditionOperator[] {
    return getFilterMenuConditionOperators(columnValueType);
  }

  getDefaultConditionValueOperator(
    columnValueType: FilterColumnValueType,
  ): FilterMenuConditionOperator {
    return getDefaultFilterMenuConditionValueOperator(columnValueType);
  }

  getDefaultMenuSelectedKeys(options: FilterHeaderOption[]): Set<string> {
    return buildDefaultFilterMenuSelection(options);
  }

  getHeaderMenuModel(
    col: number,
    resolveDisplayText?: FilterCellDisplayResolver,
    blanksLabel = "Blanks",
  ): FilterHeaderMenuModel | null {
    return this.createHeaderMenuModel(buildFilterHeaderMenuModel(
      this.context.engine.getSheet(this.context.getState().activeSheetId),
      col,
      resolveDisplayText ?? this.createCellDisplayTextResolver(),
      blanksLabel,
      this.context.engine.getTables(),
    ));
  }

  getHeaderModel(
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText?: FilterCellDisplayResolver,
  ): FilterHeaderModel | null {
    return buildFilterHeaderModel(
      this.context.engine.getSheet(this.context.getState().activeSheetId),
      visibleColStart,
      visibleColEnd,
      resolveDisplayText ?? this.createCellDisplayTextResolver(),
      this.context.engine.getTables(),
    );
  }

  getHeaderModels(
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText?: FilterCellDisplayResolver,
  ): FilterHeaderModel[] {
    return buildFilterHeaderModels(
      this.context.engine.getSheet(this.context.getState().activeSheetId),
      visibleColStart,
      visibleColEnd,
      resolveDisplayText ?? this.createCellDisplayTextResolver(),
      this.context.engine.getTables(),
    );
  }

  getInitialMenuDraftState(
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
    activeCriterion?: WorksheetFilterCriterion,
  ): FilterMenuDraftState {
    const settings = this.context.engine.getSettings();
    return getInitialWorksheetFilterMenuDraftState(
      options,
      filterColorOptions,
      columnValueType,
      this.context.engine.getLocale(),
      settings.dateOrderPreference,
      activeCriterion,
      settings.decimalSeparator,
    );
  }

  getTargetHeaderMenuModel(
    target: WorksheetFilterTarget,
    col: number,
    resolveDisplayText?: FilterCellDisplayResolver,
    blanksLabel = "Blanks",
  ): FilterHeaderMenuModel | null {
    return this.createHeaderMenuModel(buildFilterHeaderMenuModelForRegion(
      this.context.engine.getSheet(target.sheetId),
      this.context.engine.getTables(),
      target,
      col,
      resolveDisplayText ?? this.createCellDisplayTextResolver(),
      blanksLabel,
    ));
  }

  isConditionReady(draft: FilterMenuConditionDraft): boolean {
    return isFilterMenuConditionReady(draft);
  }

  reapplyFilterTarget(target: WorksheetFilterTarget): boolean {
    return filterActions.reapplyFilterTarget(this.getActionContext(), target);
  }

  reapplyRangeFilters(): boolean {
    return filterActions.reapplyRangeFilters(this.getActionContext());
  }

  setActiveHeaderMenuSource(source: SpreadsheetFilterHeaderMenuSource | null): void {
    const next = source ? cloneFilterHeaderMenuSource(source) : null;
    if (areFilterHeaderMenuSourcesEqual(this.activeHeaderMenuSource, next)) return;

    this.activeHeaderMenuSource = next;
    this.context.notify();
  }

  setFilterColumnCriterion(col: number, criterion: WorksheetFilterCriterion): boolean {
    return filterActions.setFilterColumnCriterion(
      this.getActionContext(),
      col,
      criterion,
    );
  }

  setFilterTargetColumnCriterion(
    target: WorksheetFilterTarget,
    col: number,
    criterion: WorksheetFilterCriterion,
  ): boolean {
    return filterActions.setFilterTargetColumnCriterion(
      this.getActionContext(),
      target,
      col,
      criterion,
    );
  }

  sortFilterRangeByColor(
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean {
    return filterActions.sortFilterRangeByColor(
      this.getActionContext(),
      sortCol,
      target,
      color,
    );
  }

  sortFilterRangeByColumn(sortCol: number, order: "asc" | "desc" = "asc"): boolean {
    return filterActions.sortFilterRangeByColumn(
      this.getActionContext(),
      sortCol,
      order,
    );
  }

  sortFilterTargetByColor(
    filterTarget: WorksheetFilterTarget,
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean {
    return filterActions.sortFilterTargetByColor(
      this.getActionContext(),
      filterTarget,
      sortCol,
      target,
      color,
    );
  }

  sortFilterTargetByColumn(
    target: WorksheetFilterTarget,
    sortCol: number,
    order: "asc" | "desc" = "asc",
  ): boolean {
    return filterActions.sortFilterTargetByColumn(
      this.getActionContext(),
      target,
      sortCol,
      order,
    );
  }

  sortRangeByColor(
    bounds: RectBounds,
    sortCol: number,
    target: WorksheetColorTarget,
    color?: string,
  ): boolean {
    return filterActions.sortRangeByColor(
      this.getActionContext(),
      bounds,
      sortCol,
      target,
      color,
    );
  }

  sortRangeByColumn(
    bounds: RectBounds,
    sortCol: number,
    order: "asc" | "desc" = "asc",
  ): boolean {
    return filterActions.sortRangeByColumn(
      this.getActionContext(),
      bounds,
      sortCol,
      order,
    );
  }

  private createHeaderMenuModel(
    baseModel: FilterHeaderMenuBaseModel | null,
  ): FilterHeaderMenuModel | null {
    if (!baseModel) return null;

    return {
      ...baseModel,
      commands: this.createHeaderMenuCommandModel(baseModel),
      draft: this.createHeaderMenuDraftModel(baseModel),
    };
  }

  private createHeaderMenuCommandModel(
    model: FilterHeaderMenuBaseModel,
  ): FilterHeaderMenuCommandModel {
    const source = {
      filterTarget: model.target,
      col: model.col,
    };

    return {
      clearFilter: {
        kind: "clearFilterColumn",
        ...source,
      },
      createApplyCriterionCommand: (criterion) => (
        criterion
          ? {
              kind: "setFilterCriterion",
              ...source,
              criterion,
            }
          : {
              kind: "clearFilterColumn",
              ...source,
            }
      ),
      createSortByColorCommand: (colorTarget, color) => ({
        kind: "sortByColor",
        ...source,
        colorTarget,
        ...(color ? { color } : {}),
      }),
      sortAscending: {
        kind: "sortByColumn",
        ...source,
        order: "asc",
      },
      sortDescending: {
        kind: "sortByColumn",
        ...source,
        order: "desc",
      },
    };
  }

  private createHeaderMenuDraftModel(
    model: FilterHeaderMenuBaseModel,
  ): FilterHeaderMenuDraftModel {
    const conditionOperators = this.getConditionOperatorModels(model.columnValueType);

    return {
      areCriteriaEqual: (left, right) => this.areCriteriaEqual(left, right),
      buildCriterion: (draftInput) => this.buildMenuCriterion(
        draftInput,
        model.options,
        model.filterColorOptions,
        model.columnValueType,
      ),
      conditionOperators,
      defaultConditionValueOperator: this.getDefaultConditionValueOperator(
        model.columnValueType,
      ),
      defaultSelectedKeys: this.getDefaultMenuSelectedKeys(model.options),
      initialDraftState: this.getInitialMenuDraftState(
        model.options,
        model.filterColorOptions,
        model.columnValueType,
        model.activeCriterion,
      ),
    };
  }

  private getActionContext(): filterActions.FilterActionContext {
    const state = this.context.getState();

    return {
      activeSheetId: state.activeSheetId,
      blocked: !!state.editingCell,
      engine: this.context.engine,
      selection: state.selection,
      withDocumentHistory: (action) => this.context.withDocumentHistory(action),
    };
  }

  private getConditionOperatorModels(
    columnValueType: FilterColumnValueType,
  ): FilterMenuConditionOperatorModel[] {
    return this.getConditionOperators(columnValueType).map((operator) => ({
      operator,
      needsValue: this.filterConditionOperatorNeedsValue(operator),
    }));
  }

  private createCellDisplayTextResolver(): FilterCellDisplayResolver {
    const {
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    } = this.context.engine.getSettings();
    const resolveDisplay = createCellDisplayResolverForSettings(
      locale,
      dateOrderPreference,
      decimalSeparator,
      thousandsSeparator,
      functionLanguage,
    );
    return (cell) => resolveDisplay(cell).text;
  }
}

function cloneFilterHeaderMenuSource(
  source: SpreadsheetFilterHeaderMenuSource,
): SpreadsheetFilterHeaderMenuSource {
  return {
    col: source.col,
    target: { ...source.target },
  };
}

function areFilterHeaderMenuSourcesEqual(
  left: SpreadsheetFilterHeaderMenuSource | null,
  right: SpreadsheetFilterHeaderMenuSource | null,
): boolean {
  if (left === right) return true;
  if (!left || !right) return false;
  return left.col === right.col && worksheetFilterTargetsEqual(left.target, right.target);
}

function isFilterHeaderMenuCommand(
  command: unknown,
): command is FilterHeaderMenuCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "clearFilterColumn"
    || command.kind === "setFilterCriterion"
    || command.kind === "sortByColumn"
    || command.kind === "sortByColor";
}

function isSpreadsheetToolbarFilterCommand(
  command: unknown,
): command is SpreadsheetToolbarFilterCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "clearRangeFilters"
    || command.kind === "createRangeFilterFromSelection";
}
