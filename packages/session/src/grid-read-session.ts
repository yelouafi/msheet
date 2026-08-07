import {
  createConditionalFormatEvaluationCache,
  getEffectiveCellFormat,
  type ConditionalFormatEvaluationCache,
  type ConditionalFormatEvaluationOptions,
} from "@msheet/conditional-formatting";
import {
  expandBoundsToMergedRegions,
  getMergeBounds,
} from "@msheet/core/merges";
import {
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import type {
  CellCoord,
  CellData,
  SelectionRange,
  SelectionState,
} from "@msheet/core/types";
import type {
  SpreadsheetDocumentState,
  SpreadsheetEngine,
  SpreadsheetSettings,
} from "@msheet/workbook";
import { createSpreadsheetCheckboxReadModel, type SpreadsheetCheckboxReadModel } from "./data-validation-session";
import { getStableCellData } from "./cell-data";
import type { SpreadsheetReferenceHighlight } from "./reference-highlight-session";
import {
  createCellDisplayResolver as createCellDisplayResolverForSettings,
  getCellDisplayTextAlign as getResolvedCellDisplayTextAlign,
  getCellDisplayTextColor as getResolvedCellDisplayTextColor,
  type CellDisplayResolver,
  type FormattedCellDisplay,
} from "./cell-display";
import {
  createPivotTableCellStyleReadModel,
  type SpreadsheetPivotTableCellStyleReadModel,
} from "./pivot-table-grid-read-model";

export type SpreadsheetGridReadDisplaySettings = Pick<
  SpreadsheetSettings,
  | "dateOrderPreference"
  | "decimalSeparator"
  | "functionLanguage"
  | "locale"
  | "thousandsSeparator"
>;

export interface GridReadSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  editingSheetId: string | null;
  selection: SelectionState;
}

export interface CellReadOptions {
  sheetId?: string;
  resolveMergeAnchor?: boolean;
  context?: CellReadContext;
  conditionalFormatCache?: ConditionalFormatEvaluationCache;
}

export interface CellReadContext {
  readonly conditionalFormatCache: ConditionalFormatEvaluationCache;
  readonly conditionalFormatOptions: ConditionalFormatEvaluationOptions;
}

export interface CellMergeState {
  anchor: CellCoord;
  isAnchor: boolean;
  isCovered: boolean;
  rowSpan: number;
  colSpan: number;
}

export interface CellReadModel {
  coord: CellCoord;
  anchor: CellCoord;
  bounds: RectBounds;
  cell: CellData | undefined;
  isAnchor: boolean;
  isCovered: boolean;
  isMerged: boolean;
  isActive: boolean;
  isSelected: boolean;
  isEditing: boolean;
  checkbox?: SpreadsheetCheckboxReadModel;
  pivotTableStyle?: SpreadsheetPivotTableCellStyleReadModel;
}

export interface GridReadSessionContext {
  readonly engine: SpreadsheetEngine;
  getActiveReferenceHighlights(): SpreadsheetReferenceHighlight[];
  getState(): GridReadSessionState;
}

export interface SpreadsheetGridReadSessionApi {
  createCellDisplayResolver(): CellDisplayResolver;
  createCellReadContext(): CellReadContext;
  getActiveReferenceHighlights(): SpreadsheetReferenceHighlight[];
  getCellDisplayTextAlign(cell: CellData | undefined): "left" | "center" | "right";
  getCellDisplayTextColor(
    cell: CellData | undefined,
    display?: FormattedCellDisplay,
  ): string;
  getCellMergeBounds(row: number, col: number, sheetId?: string): RectBounds;
  getCellMergeState(row: number, col: number, sheetId?: string): CellMergeState;
  getCellReadModel(
    row: number,
    col: number,
    options?: CellReadOptions,
  ): CellReadModel;
  getCellReadModels(
    bounds: RectBounds,
    options?: CellReadOptions,
  ): CellReadModel[];
  getDisplaySettings(): SpreadsheetGridReadDisplaySettings;
  getDocumentState(): SpreadsheetDocumentState;
  getDocumentRevision(): number;
  getEffectiveCellData(
    row: number,
    col: number,
    options?: CellReadOptions,
  ): CellData | undefined;
  getGridSize(): { cols: number; rows: number };
  getStableCellMergeState(
    row: number,
    col: number,
    previous?: CellMergeState,
    sheetId?: string,
  ): CellMergeState;
  getStableEffectiveCellData(
    row: number,
    col: number,
    previous?: CellData,
    options?: CellReadOptions,
  ): CellData | undefined;
  getStoredCellData(row: number, col: number, sheetId?: string): CellData | undefined;
}

export class GridReadSessionFacet implements SpreadsheetGridReadSessionApi {
  constructor(private readonly context: GridReadSessionContext) {}

  getDocumentState(): SpreadsheetDocumentState {
    return this.context.engine.getState();
  }

  getDocumentRevision(): number {
    return this.context.engine.getRuntimeRevision();
  }

  getGridSize(): { cols: number; rows: number } {
    return this.context.engine.getSheetGridSize(
      this.context.getState().activeSheetId,
    );
  }

  getDisplaySettings(): SpreadsheetGridReadDisplaySettings {
    const {
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    } = this.context.engine.getSettings();

    return {
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    };
  }

  createCellDisplayResolver(): CellDisplayResolver {
    const {
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    } = this.getDisplaySettings();

    return createCellDisplayResolverForSettings(
      locale,
      dateOrderPreference,
      decimalSeparator,
      thousandsSeparator,
      functionLanguage,
    );
  }

  getCellDisplayTextAlign(cell: CellData | undefined): "left" | "center" | "right" {
    return getResolvedCellDisplayTextAlign(cell);
  }

  getCellDisplayTextColor(
    cell: CellData | undefined,
    display?: FormattedCellDisplay,
  ): string {
    return getResolvedCellDisplayTextColor(cell, display, "");
  }

  createCellReadContext(): CellReadContext {
    const conditionalFormatCache = createConditionalFormatEvaluationCache();
    return {
      conditionalFormatCache,
      conditionalFormatOptions: this.getConditionalFormatEvaluationOptions(
        conditionalFormatCache,
      ),
    };
  }

  getStoredCellData(
    row: number,
    col: number,
    sheetId: string = this.context.getState().activeSheetId,
  ): CellData | undefined {
    return this.context.engine.getCellData(sheetId, row, col);
  }

  getEffectiveCellData(
    row: number,
    col: number,
    options: CellReadOptions = {},
  ): CellData | undefined {
    const state = this.context.getState();
    const sheetId = options.sheetId ?? state.activeSheetId;
    const sheet = this.context.engine.getSheet(sheetId);
    const coord = options.resolveMergeAnchor === false
      ? { row, col }
      : this.getCellMergeState(row, col, sheetId).anchor;
    const cell = this.context.engine.getCellData(sheetId, coord.row, coord.col);
    const format = getEffectiveCellFormat(
      sheet,
      coord,
      cell?.format,
      options.context?.conditionalFormatOptions
        ?? this.getConditionalFormatEvaluationOptions(options.conditionalFormatCache),
    );
    if (!cell) {
      return format ? { input: "", value: null, format } : undefined;
    }
    return format === cell.format
      ? cell
      : {
          ...cell,
          ...(format ? { format } : {}),
        };
  }

  getStableEffectiveCellData(
    row: number,
    col: number,
    previous?: CellData,
    options: CellReadOptions = {},
  ): CellData | undefined {
    return getStableCellData(previous, this.getEffectiveCellData(row, col, options));
  }

  getCellReadModel(
    row: number,
    col: number,
    options: CellReadOptions = {},
  ): CellReadModel {
    const state = this.context.getState();
    const sheetId = options.sheetId ?? state.activeSheetId;
    const mergeInfo = this.context.engine.getMergeInfo(sheetId, { row, col });
    const bounds = mergeInfo
      ? normalizeBounds(mergeInfo.region)
      : {
          topLeft: { row, col },
          bottomRight: { row, col },
        };
    const rowSpan = bounds.bottomRight.row - bounds.topLeft.row + 1;
    const colSpan = bounds.bottomRight.col - bounds.topLeft.col + 1;
    const mergeAnchor = mergeInfo?.anchor ?? { row, col };
    const anchor = options.resolveMergeAnchor === false
      ? { row, col }
      : mergeAnchor;
    const cell = this.getEffectiveCellData(anchor.row, anchor.col, {
      ...options,
      sheetId,
      resolveMergeAnchor: false,
    });
    const isActive =
      sheetId === state.activeSheetId &&
      state.selection.activeCell.row === anchor.row &&
      state.selection.activeCell.col === anchor.col;
    const isEditing =
      state.editingSheetId === sheetId &&
      state.editingCell?.row === anchor.row &&
      state.editingCell?.col === anchor.col;
    const isSelected =
      sheetId === state.activeSheetId &&
      isBoundsInSelection(bounds, state.selection);
    const pivotTableStyle = createPivotTableCellStyleReadModel(
      this.context.engine,
      sheetId,
      anchor.row,
      anchor.col,
    );
    const checkbox = createSpreadsheetCheckboxReadModel(this.context.engine, sheetId, anchor);

    return {
      coord: { row, col },
      anchor,
      bounds,
      cell,
      isAnchor: mergeInfo?.isAnchor ?? true,
      isCovered: mergeInfo ? !mergeInfo.isAnchor : false,
      isMerged: rowSpan > 1 || colSpan > 1,
      isActive,
      isSelected,
      isEditing,
      ...(checkbox ? { checkbox } : {}),
      ...(pivotTableStyle ? { pivotTableStyle } : {}),
    };
  }

  getCellReadModels(
    bounds: RectBounds,
    options: CellReadOptions = {},
  ): CellReadModel[] {
    const state = this.context.getState();
    const sheetId = options.sheetId ?? state.activeSheetId;
    const sheet = this.context.engine.getSheet(sheetId);
    if (!sheet) return [];

    const renderBounds = expandBoundsToMergedRegions(sheet, normalizeBounds(bounds));
    const cells: CellReadModel[] = [];

    for (let row = renderBounds.topLeft.row; row <= renderBounds.bottomRight.row; row += 1) {
      for (let col = renderBounds.topLeft.col; col <= renderBounds.bottomRight.col; col += 1) {
        const model = this.getCellReadModel(row, col, {
          ...options,
          sheetId,
          resolveMergeAnchor: true,
        });
        if (model.isCovered) continue;
        cells.push(model);
      }
    }

    return cells;
  }

  getCellMergeBounds(
    row: number,
    col: number,
    sheetId: string = this.context.getState().activeSheetId,
  ): RectBounds {
    return getMergeBounds(this.context.engine.getSheet(sheetId), { row, col });
  }

  getCellMergeState(
    row: number,
    col: number,
    sheetId: string = this.context.getState().activeSheetId,
  ): CellMergeState {
    const info = this.context.engine.getMergeInfo(sheetId, { row, col });
    if (!info) {
      return {
        anchor: { row, col },
        isAnchor: true,
        isCovered: false,
        rowSpan: 1,
        colSpan: 1,
      };
    }

    const bounds = normalizeBounds(info.region);
    return {
      anchor: { ...info.anchor },
      isAnchor: info.isAnchor,
      isCovered: !info.isAnchor,
      rowSpan: bounds.bottomRight.row - bounds.topLeft.row + 1,
      colSpan: bounds.bottomRight.col - bounds.topLeft.col + 1,
    };
  }

  getStableCellMergeState(
    row: number,
    col: number,
    previous?: CellMergeState,
    sheetId: string = this.context.getState().activeSheetId,
  ): CellMergeState {
    const next = this.getCellMergeState(row, col, sheetId);
    if (previous && areCellMergeStatesEqual(previous, next)) return previous;
    return next;
  }

  getActiveReferenceHighlights(): SpreadsheetReferenceHighlight[] {
    return this.context.getActiveReferenceHighlights();
  }

  private getConditionalFormatEvaluationOptions(
    cache?: ConditionalFormatEvaluationCache,
  ): ConditionalFormatEvaluationOptions {
    const document = this.context.engine.getState();
    const settings = this.context.engine.getSettings();
    return {
      sheets: document.sheets,
      sheetOrder: document.sheetOrder,
      namedRanges: document.namedRanges,
      locale: this.context.engine.getLocale(),
      dateOrderPreference: settings.dateOrderPreference,
      decimalSeparator: settings.decimalSeparator,
      thousandsSeparator: settings.thousandsSeparator,
      functionRegistry: this.context.engine.getFormulaFunctionRegistry(),
      ...(cache ? { cache } : {}),
    };
  }
}

function areCellMergeStatesEqual(
  left: CellMergeState | undefined,
  right: CellMergeState,
): boolean {
  return !!left &&
    left.anchor.row === right.anchor.row &&
    left.anchor.col === right.anchor.col &&
    left.isAnchor === right.isAnchor &&
    left.isCovered === right.isCovered &&
    left.rowSpan === right.rowSpan &&
    left.colSpan === right.colSpan;
}

function isBoundsContainedInRange(bounds: RectBounds, range: SelectionRange | RectBounds): boolean {
  const target = normalizeBounds(bounds);
  const container = normalizeBounds(range);
  return (
    target.topLeft.row >= container.topLeft.row
    && target.bottomRight.row <= container.bottomRight.row
    && target.topLeft.col >= container.topLeft.col
    && target.bottomRight.col <= container.bottomRight.col
  );
}

function isBoundsInSelection(bounds: RectBounds, selection: SelectionState): boolean {
  return selection.ranges.some((range) => isBoundsContainedInRange(bounds, range));
}
