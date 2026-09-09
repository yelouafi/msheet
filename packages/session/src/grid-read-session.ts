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
  WorkbookReadView,
} from "@msheet/workbook";
import {
  createSpreadsheetCheckboxReadModel,
  type SpreadsheetCheckboxReadModel,
} from "./data-validation-session";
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
  cell: WorkbookReadView<CellData> | undefined;
  isAnchor: boolean;
  isCovered: boolean;
  isMerged: boolean;
  isActive: boolean;
  isSelected: boolean;
  isEditing: boolean;
  checkbox?: SpreadsheetCheckboxReadModel;
  pivotTableStyle?: SpreadsheetPivotTableCellStyleReadModel;
}

type DocumentCellReadModel = Omit<
  CellReadModel,
  "isActive" | "isEditing" | "isSelected"
>;

interface DocumentCellReadCache {
  batches: Map<string, readonly DocumentCellReadModel[]>;
  cells: Map<string, DocumentCellReadModel>;
  revision: number;
}

const MAX_DOCUMENT_CELL_READ_CACHE_SIZE = 50_000;
const MAX_DOCUMENT_CELL_READ_BATCH_CACHE_SIZE = 128;

export interface GridReadSessionContext {
  readonly engine: SpreadsheetEngine;
  getActiveReferenceHighlights(): SpreadsheetReferenceHighlight[];
  getState(): GridReadSessionState;
}

export interface SpreadsheetGridReadSessionApi {
  createCellDisplayResolver(): CellDisplayResolver;
  createCellReadContext(): CellReadContext;
  getActiveReferenceHighlights(): SpreadsheetReferenceHighlight[];
  getCellDisplayTextAlign(
    cell: WorkbookReadView<CellData> | undefined,
  ): "left" | "center" | "right";
  getCellDisplayTextColor(
    cell: WorkbookReadView<CellData> | undefined,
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
  getDocumentState(): WorkbookReadView<SpreadsheetDocumentState>;
  getDocumentRevision(): number;
  getEffectiveCellData(
    row: number,
    col: number,
    options?: CellReadOptions,
  ): WorkbookReadView<CellData> | undefined;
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
    previous?: WorkbookReadView<CellData>,
    options?: CellReadOptions,
  ): WorkbookReadView<CellData> | undefined;
  getStoredCellData(row: number, col: number, sheetId?: string): WorkbookReadView<CellData> | undefined;
}

export class GridReadSessionFacet implements SpreadsheetGridReadSessionApi {
  private documentCellReadCache: DocumentCellReadCache | null = null;
  private sessionCellReadCache = new WeakMap<DocumentCellReadModel, CellReadModel>();
  private sessionCellReadCacheState: GridReadSessionState | null = null;

  constructor(private readonly context: GridReadSessionContext) {}

  getDocumentState(): WorkbookReadView<SpreadsheetDocumentState> {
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

  getCellDisplayTextAlign(
    cell: WorkbookReadView<CellData> | undefined,
  ): "left" | "center" | "right" {
    return getResolvedCellDisplayTextAlign(cell);
  }

  getCellDisplayTextColor(
    cell: WorkbookReadView<CellData> | undefined,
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
  ): WorkbookReadView<CellData> | undefined {
    return this.context.engine.getCellData(sheetId, row, col);
  }

  getEffectiveCellData(
    row: number,
    col: number,
    options: CellReadOptions = {},
  ): WorkbookReadView<CellData> | undefined {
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
    previous?: WorkbookReadView<CellData>,
    options: CellReadOptions = {},
  ): WorkbookReadView<CellData> | undefined {
    return getStableCellData(
      previous,
      this.getEffectiveCellData(row, col, options),
    );
  }

  getCellReadModel(
    row: number,
    col: number,
    options: CellReadOptions = {},
  ): CellReadModel {
    const state = this.context.getState();
    const sheetId = options.sheetId ?? state.activeSheetId;
    const documentModel = this.getDocumentCellReadModel(
      row,
      col,
      sheetId,
      options,
    );

    return this.getSessionCellReadModel(documentModel, state, sheetId);
  }

  private getDocumentCellReadModel(
    row: number,
    col: number,
    sheetId: string,
    options: CellReadOptions,
  ): DocumentCellReadModel {
    const cache = this.getDocumentCellReadCache();
    const resolveMergeAnchor = options.resolveMergeAnchor !== false;
    const cacheKey = `${sheetId}:${resolveMergeAnchor ? "anchor" : "cell"}:${row}:${col}`;
    const cached = cache.cells.get(cacheKey);
    if (cached) return cached;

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
    const anchor = resolveMergeAnchor ? mergeAnchor : { row, col };
    const cell = this.getEffectiveCellData(anchor.row, anchor.col, {
      ...options,
      sheetId,
      resolveMergeAnchor: false,
    });
    const pivotTableStyle = createPivotTableCellStyleReadModel(
      this.context.engine,
      sheetId,
      anchor.row,
      anchor.col,
    );
    const checkbox = createSpreadsheetCheckboxReadModel(this.context.engine, sheetId, anchor);

    const model: DocumentCellReadModel = {
      coord: { row, col },
      anchor,
      bounds,
      cell,
      isAnchor: mergeInfo?.isAnchor ?? true,
      isCovered: mergeInfo ? !mergeInfo.isAnchor : false,
      isMerged: rowSpan > 1 || colSpan > 1,
      ...(checkbox ? { checkbox } : {}),
      ...(pivotTableStyle ? { pivotTableStyle } : {}),
    };

    if (cache.cells.size >= MAX_DOCUMENT_CELL_READ_CACHE_SIZE) {
      cache.cells.clear();
      cache.batches.clear();
      this.resetSessionCellReadCache();
    }
    cache.cells.set(cacheKey, model);
    return model;
  }

  getCellReadModels(
    bounds: RectBounds,
    options: CellReadOptions = {},
  ): CellReadModel[] {
    const state = this.context.getState();
    const sheetId = options.sheetId ?? state.activeSheetId;
    const sheet = this.context.engine.getSheet(sheetId);
    if (!sheet) return [];

    const renderBounds = expandBoundsToMergedRegions(
      sheet,
      normalizeBounds(bounds),
    );
    const documentCache = this.getDocumentCellReadCache();
    const batchKey = [
      sheetId,
      renderBounds.topLeft.row,
      renderBounds.topLeft.col,
      renderBounds.bottomRight.row,
      renderBounds.bottomRight.col,
    ].join(":");
    let documentModels = documentCache.batches.get(batchKey);

    if (!documentModels) {
      const nextDocumentModels: DocumentCellReadModel[] = [];
      for (let row = renderBounds.topLeft.row; row <= renderBounds.bottomRight.row; row += 1) {
        for (let col = renderBounds.topLeft.col; col <= renderBounds.bottomRight.col; col += 1) {
          const model = this.getDocumentCellReadModel(row, col, sheetId, {
            ...options,
            sheetId,
            resolveMergeAnchor: true,
          });
          if (model.isCovered) continue;
          nextDocumentModels.push(model);
        }
      }
      documentModels = nextDocumentModels;
      if (documentCache.batches.size >= MAX_DOCUMENT_CELL_READ_BATCH_CACHE_SIZE) {
        const oldestKey = documentCache.batches.keys().next().value;
        if (oldestKey !== undefined) documentCache.batches.delete(oldestKey);
      }
      documentCache.batches.set(batchKey, documentModels);
    }

    return documentModels.map((model) =>
      this.getSessionCellReadModel(model, state, sheetId)
    );
  }

  private getDocumentCellReadCache(): DocumentCellReadCache {
    const revision = this.context.engine.getRuntimeRevision();
    if (this.documentCellReadCache?.revision === revision) {
      return this.documentCellReadCache;
    }

    this.documentCellReadCache = {
      batches: new Map(),
      cells: new Map(),
      revision,
    };
    this.resetSessionCellReadCache();
    return this.documentCellReadCache;
  }

  private getSessionCellReadModel(
    model: DocumentCellReadModel,
    state: GridReadSessionState,
    sheetId: string,
  ): CellReadModel {
    if (this.sessionCellReadCacheState !== state) {
      this.sessionCellReadCacheState = state;
      this.sessionCellReadCache = new WeakMap();
    }

    const cached = this.sessionCellReadCache.get(model);
    if (cached) return cached;

    const { anchor, bounds } = model;
    const sessionModel: CellReadModel = {
      ...model,
      isActive:
        sheetId === state.activeSheetId
        && state.selection.activeCell.row === anchor.row
        && state.selection.activeCell.col === anchor.col,
      isEditing:
        state.editingSheetId === sheetId
        && state.editingCell?.row === anchor.row
        && state.editingCell?.col === anchor.col,
      isSelected:
        sheetId === state.activeSheetId
        && isBoundsInSelection(bounds, state.selection),
    };
    this.sessionCellReadCache.set(model, sessionModel);
    return sessionModel;
  }

  private resetSessionCellReadCache(): void {
    this.sessionCellReadCacheState = null;
    this.sessionCellReadCache = new WeakMap();
  }

  getCellMergeBounds(
    row: number,
    col: number,
    sheetId: string = this.context.getState().activeSheetId,
  ): RectBounds {
    return getMergeBounds(
      this.context.engine.getSheet(sheetId),
      { row, col },
    );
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
      workbookName: this.context.engine.getWorkbookName(),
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
