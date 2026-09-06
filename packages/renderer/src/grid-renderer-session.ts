import {
  buildGridLayoutMetrics,
  type GridLayoutMetrics,
  type LayoutOverscan,
} from "@msheet/grid-layout";
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
} from "@msheet/core/spreadsheet-defaults";
import type {
  CellCoord,
  SelectionState,
  SheetObjectAnchor,
} from "@msheet/core/types";
import {
  getWorksheetEffectiveHiddenColumns,
  getWorksheetEffectiveHiddenRows,
  getWorksheetOutlineHiddenMap,
} from "@msheet/core/worksheet-outline";
import { createChartPointRenderViewModel } from "@msheet/charts";
import type { RectBounds } from "@msheet/core/bounds";
import type {
  CellDisplayResolver,
  CellReadContext,
  CellReadModel,
  CellReadOptions,
  FormattedCellDisplay,
  FormulaAssistState,
  SessionState,
  SpreadsheetClipboardPayload,
  SpreadsheetClipboardSessionApi,
  SpreadsheetDataValidationSessionApi,
  SpreadsheetEditorSessionApi,
  SpreadsheetFilterHeaderMenuSource,
  SpreadsheetFilterSessionApi,
  SpreadsheetGridReadDisplaySettings,
  SpreadsheetGridReadSessionApi,
  SpreadsheetPivotTableSessionApi,
  SpreadsheetPrintSessionApi,
  SpreadsheetSelectionSessionApi,
  SpreadsheetSheetObjectSessionApi,
  SpreadsheetStructuralSessionApi,
  SpreadsheetTableSessionApi,
} from "@msheet/session";
import type { BorderOverlayKeys } from "./border-overlay";
import {
  createGridCellEditorFormulaAssistViewModel,
  type GridCellEditorOverlaySource,
} from "./cell-editor-overlay-view-model";
import {
  getGridFilterHeaderTargetKey,
  type GridFilterHeaderButtonViewModel,
  type GridFilterHeaderMenuCommandModel,
  type GridFilterHeaderModel,
  type GridFilterHeaderMenuSource,
  type GridFilterHeaderTarget,
} from "./filter-header-overlay-view-model";
import type {
  GridFrameClipboardModel,
  GridFrameFillModel,
  GridFrameReferenceHighlightModel,
} from "./grid-frame-model";
import {
  createGridRendererInput,
  type CreateGridRendererInput,
  type GridRendererInput,
  type GridRendererInputSheetOverlays,
  type GridRendererInputTables,
} from "./grid-renderer-input";
import {
  createGridRendererCellSource,
} from "./grid-renderer-cell-source";
import type { GridDataValidationDropdownOverlaySource } from "./data-validation-dropdown-overlay-view-model";
import type { GridCheckboxOverlaySource } from "./checkbox-overlay-view-model";
import { getCellLayoutRect } from "@msheet/grid-layout";
import type { SelectionOverlaySpillAnchor } from "./selection-overlay";
import type {
  CanvasCellSourceReader,
  CanvasCellSourceReadModel,
} from "./sheet-canvas-cell-model";
import type {
  GridRuntimeWindowState,
} from "./grid-runtime";
import {
  DEFAULT_GRID_RENDER_SURFACE_CHROME,
  getFreezePaneMetrics,
  type FreezePaneMetrics,
  type GridRenderTransactionOptions,
  type RenderSurfaceChrome,
} from "./transaction";
import {
  createGridPageLayoutViewModel,
  type GridPageLayoutViewModel,
  type GridPageViewMode,
} from "./page-layout-view-model";
import type { GridReadCell, GridReadWorksheet } from "./grid-read-types";

export const DEFAULT_GRID_RENDER_WINDOW_OVERSCAN: LayoutOverscan = {
  x: 240,
  y: 96,
};

const MAX_GRID_RENDERER_CELL_READ_CACHE_SIZE = 20_000;
const MAX_GRID_RENDERER_CELL_READ_BATCH_CACHE_SIZE = 64;

const gridRendererCellsSourceCache = new WeakMap<
  GridRendererSession,
  {
    renderKey: string;
    source: GridRendererSessionCellsSource<any, any>;
  }
>();

const gridRendererDocumentSectionsCache = new WeakMap<
  GridRendererSession,
  {
    activeSheetId: string;
    borderOverlayKeys: BorderOverlayKeys;
    documentRevision: number;
    tables: GridRendererInputTables["tables"];
  }
>();

const gridRendererPageLayoutCache = new WeakMap<
  GridRendererSession,
  {
    activeSheetId: string;
    documentRevision: number;
    layout: GridLayoutMetrics;
    models: Partial<Record<Exclude<GridPageViewMode, "normal">, GridPageLayoutViewModel>>;
  }
>();

export type GridRendererSessionClipboard = Pick<
  NonNullable<SessionState["clipboard"]>,
  "bounds" | "sourceSheetId"
>;

export type GridRendererSessionState = Omit<
  Pick<
    SessionState,
    | "activeSheetId"
    | "clipboard"
    | "clipboardMode"
    | "clipboardOverlayVisible"
    | "editorSelectionEnd"
    | "editorSelectionStart"
    | "editingCell"
    | "editingSheetId"
    | "selection"
  >,
  "clipboard"
> & {
  clipboard: GridRendererSessionClipboard | null;
};

export type GridRendererSessionDocumentState = Pick<
  ReturnType<SpreadsheetGridReadSessionApi["getDocumentState"]>,
  "sheets" | "tables"
> & {
  pivotTables?: ReturnType<SpreadsheetGridReadSessionApi["getDocumentState"]>["pivotTables"];
  sheetObjects?: ReturnType<SpreadsheetGridReadSessionApi["getDocumentState"]>["sheetObjects"];
};

export type GridRendererSessionDisplaySettings =
  SpreadsheetGridReadDisplaySettings;

export type GridRendererSessionGridSize =
  ReturnType<SpreadsheetGridReadSessionApi["getGridSize"]>;

export interface GridRendererSessionKeyInput {
  alt?: boolean;
  code?: string;
  ctrl?: boolean;
  key: string;
  meta?: boolean;
  shift?: boolean;
}

export interface GridRendererSessionClipboardSelectionData {
  payload: SpreadsheetClipboardPayload | null;
  text: string;
}

export type GridRendererSessionClipboardApi = Pick<
  SpreadsheetClipboardSessionApi,
  | "copy"
  | "copySelectionAsTSV"
  | "cut"
  | "getMimeType"
  | "getPayload"
  | "paste"
  | "pastePayload"
  | "pasteText"
>;

export type GridRendererSessionInvalidationListener = () => void;

export interface GridRendererInteractionSession {
  focusEditor: (start?: number, end?: number) => void;
  focusGrid: () => void;
  handleGridKey: (input: GridRendererSessionKeyInput) => boolean;
  pointerDownOnCell: (
    coord: CellCoord,
    shift?: boolean,
    additive?: boolean,
  ) => boolean;
  pointerMoveToCell: (coord: CellCoord) => void;
  pointerUp: () => void;
}

export interface GridRendererInvalidationSource {
  subscribeRendererInvalidation: (
    listener: GridRendererSessionInvalidationListener,
  ) => () => void;
}

export interface GridRendererContextMenuSession<TContextMenuKind, TContextMenuModel> {
  gridContextMenu: {
    getModel: (kind: TContextMenuKind) => TContextMenuModel;
  };
}

export type GridRendererSessionFilters = Omit<
  Pick<
    SpreadsheetFilterSessionApi,
    | "clearActiveHeaderMenuSource"
    | "dispatchHeaderMenuCommand"
    | "getActiveHeaderMenuSource"
    | "getHeaderModels"
    | "getTargetHeaderMenuModel"
    | "setActiveHeaderMenuSource"
  >,
  "getHeaderModels" | "getTargetHeaderMenuModel"
> & {
  getHeaderModels: () => readonly GridFilterHeaderModel[];
  getTargetHeaderMenuModel: (
    target: GridFilterHeaderTarget,
    col: number,
  ) => unknown | null;
};

export type GridRendererSessionSelection = Pick<
  SpreadsheetSelectionSessionApi,
  | "autofillTo"
  | "extendColumnHeaderSelection"
  | "extendRowHeaderSelection"
  | "getAutofillPlan"
  | "getFocusCell"
  | "prepareBodyContextMenuSelection"
  | "prepareColumnHeaderContextMenuSelection"
  | "prepareRowHeaderContextMenuSelection"
  | "selectAllHeaders"
  | "selectColumnHeader"
  | "selectRowHeader"
  | "selectTableRange"
>;

export type GridRendererSessionStructural = Pick<
  SpreadsheetStructuralSessionApi,
  "setColumnWidth" | "setRowHeight"
>;

export type GridRendererSessionTables = Pick<
  SpreadsheetTableSessionApi,
  | "createSetColumnTotalCommand"
  | "dispatchTotalRowCommand"
  | "resize"
>;

export type GridRendererSessionPivotTables = Pick<
  SpreadsheetPivotTableSessionApi,
  "getGridOverlayReadModel"
>;

export type GridRendererSessionCellReadModel = CellReadModel;

export type GridRendererSessionCellDisplay = FormattedCellDisplay;

export type GridRendererSessionCellDisplayResolver = CellDisplayResolver;

export type GridRendererSessionCellTextAlign = "left" | "center" | "right";

export type GridRendererSessionCellReadOptions<TReadContext = CellReadContext> =
  Omit<CellReadOptions, "context"> & {
    context?: TReadContext;
  };

export interface GridRendererSessionCellReadProvider<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> {
  createCellReadContext: () => TReadContext;
  getCellReadModel: (
    row: number,
    col: number,
    options?: GridRendererSessionCellReadOptions<TReadContext>,
  ) => TReadModel;
  getCellReadModels: (
    bounds: RectBounds,
    options?: GridRendererSessionCellReadOptions<TReadContext>,
  ) => readonly TReadModel[];
}

export type GridRendererSessionGridReadApi<
  TReadModel extends CanvasCellSourceReadModel = CanvasCellSourceReadModel,
  TReadContext = any,
> = Pick<
  SpreadsheetGridReadSessionApi,
  | "createCellDisplayResolver"
  | "getActiveReferenceHighlights"
  | "getCellDisplayTextAlign"
  | "getCellDisplayTextColor"
  | "getDisplaySettings"
  | "getDocumentRevision"
  | "getGridSize"
  | "getStoredCellData"
> & GridRendererSessionCellReadProvider<TReadModel, TReadContext> & {
  getDocumentState: () => GridRendererSessionDocumentState;
};

export type GridRendererSessionFormulaAssistState = FormulaAssistState;

export type GridRendererSessionEditor = Pick<
  SpreadsheetEditorSessionApi,
  | "doubleClickCell"
  | "getFormulaArgumentSeparator"
  | "getFormulaAssistState"
  | "getFormulaAutocompleteResult"
  | "getFormulaRefs"
  | "getFormulaRefTextSegments"
  | "getFormulaSignatureHelpResult"
  | "isFormulaMode"
  | "resolveFormulaSignatureOptionIndex"
>;

export interface GridRendererSession {
  clipboard: GridRendererSessionClipboardApi;
  dataValidation?: Pick<SpreadsheetDataValidationSessionApi, "getDropdownReadModel">;
  editor: GridRendererSessionEditor;
  filters: GridRendererSessionFilters;
  grid: GridRendererSessionGridReadApi;
  pivotTables?: GridRendererSessionPivotTables;
  printing?: Pick<SpreadsheetPrintSessionApi, "getPageLayoutReadModel">;
  selection: GridRendererSessionSelection;
  sheetObjects?: Pick<
    SpreadsheetSheetObjectSessionApi,
    | "dispatchCommand"
    | "formatChartValue"
    | "getChartValueDisplayFormat"
    | "getPivotChartReadModel"
    | "getPivotSlicerReadModel"
    | "getReadModel"
  > & Partial<Pick<
    SpreadsheetSheetObjectSessionApi,
    "dispatchCommandAsync"
  >>;
  structural: GridRendererSessionStructural;
  tables: GridRendererSessionTables;
  getState: () => GridRendererSessionState;
}

export function createGridRendererContextMenuModelFromSession<
  TContextMenuKind,
  TContextMenuModel,
>(
  session: GridRendererContextMenuSession<TContextMenuKind, TContextMenuModel> | null | undefined,
  kind: TContextMenuKind | null | undefined,
): TContextMenuModel | null {
  if (!session || kind == null) return null;
  return session.gridContextMenu.getModel(kind);
}

export interface GridRendererSessionCellsSource<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> {
  reader: CanvasCellSourceReader<TReadModel, TReadContext>;
  resolveCellDisplay: GridRendererSessionCellDisplayResolver;
  resolveCellTextAlign: (
    cell: GridReadCell | undefined,
  ) => GridRendererSessionCellTextAlign;
  resolveCellTextColor: (
    cell: GridReadCell | undefined,
    display?: GridRendererSessionCellDisplay,
  ) => string;
  renderKey: string;
}

export type GridRendererSessionWithCells<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> = Omit<GridRendererSession, "grid"> & {
  grid: GridRendererSessionGridReadApi<TReadModel, TReadContext>;
};

export type GridRendererSessionLayoutSheet =
  Pick<
    GridReadWorksheet,
    | "columnWidths"
    | "rowHeights"
    | "hiddenColumns"
    | "hiddenRows"
    | "filteredRows"
    | "rowGroups"
    | "columnGroups"
  >
  | null
  | undefined;

export interface CreateGridRendererWindowStateInputFromSessionOptions {
  chrome?: RenderSurfaceChrome;
  cols?: number;
  layout?: GridLayoutMetrics;
  onViewportChange?: () => void;
  overscan?: LayoutOverscan;
  rows?: number;
  splitPane?: GridRenderTransactionOptions["splitPane"];
  splitPaneSheetId?: string;
}

export interface GridRendererWindowStateInput {
  activeSheetId: string;
  chrome: RenderSurfaceChrome;
  cols: number;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  onViewportChange?: () => void;
  overscan?: LayoutOverscan;
  rows: number;
  splitPane?: GridRenderTransactionOptions["splitPane"];
  splitPaneSheetId?: string;
}

export type GridRendererWindowState = GridRuntimeWindowState;

export interface GridRendererWindowViewportRuntime {
  syncWindowState: (input: GridRendererWindowStateInput) => GridRendererWindowState;
}

export type CreateGridRendererInputFromSessionOptions<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
  TFilterMenu = unknown,
> = Omit<
  CreateGridRendererInput<
    TReadModel,
    TReadContext,
    TFilterTarget,
    TSort,
    TFilterMenu
  >,
  | "borderOverlayKeys"
  | "cells"
  | "clipboard"
  | "fill"
  | "fillPreview"
  | "freeze"
  | "headers"
  | "pageLayout"
  | "referenceHighlights"
  | "sheetOverlays"
  | "tables"
  | "tableResizePreview"
> & {
  pageViewMode?: GridPageViewMode;
  showFormulas?: boolean;
  zoom?: number;
};

export interface GridRendererSessionFilterHeaderMenuInput<
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
> extends Omit<SpreadsheetFilterHeaderMenuSource, "target"> {
  target: TFilterTarget;
}

export function createGridRendererFreezeFromSession(
  session: GridRendererSession,
  layout: GridLayoutMetrics,
): FreezePaneMetrics {
  const { activeSheetId } = session.getState();
  const activeSheet = session.grid.getDocumentState().sheets[activeSheetId];

  return getFreezePaneMetrics(layout, {
    frozenColumns: activeSheet?.frozenColumns ?? 0,
    frozenRows: activeSheet?.frozenRows ?? 0,
  });
}

export function getGridRendererGridSizeFromSession(
  session: GridRendererSession,
): GridRendererSessionGridSize {
  const { cols, rows } = session.grid.getGridSize();

  return {
    cols: Math.max(0, cols),
    rows: Math.max(0, rows),
  };
}

export function createGridRendererLayoutMetrics(
  rows: number,
  cols: number,
  sheet: GridRendererSessionLayoutSheet,
  zoom: number = 1,
): GridLayoutMetrics {
  return buildGridLayoutMetrics({
    rows,
    cols,
    columnWidths: scaleGridDimensionRecord(sheet?.columnWidths, zoom),
    rowHeights: scaleGridDimensionRecord(sheet?.rowHeights, zoom),
    hiddenColumns: getWorksheetEffectiveHiddenColumns(sheet),
    hiddenRows: getWorksheetEffectiveHiddenRows(sheet),
    defaultColumnWidth: DEFAULT_COL_WIDTH * zoom,
    defaultRowHeight: DEFAULT_ROW_HEIGHT * zoom,
  });
}

export function createGridRendererLayoutFromSession(
  session: GridRendererSession,
  zoom: number = 1,
): GridLayoutMetrics {
  const { cols, rows } = getGridRendererGridSizeFromSession(session);
  const { activeSheetId } = session.getState();
  const activeSheet = session.grid.getDocumentState().sheets[activeSheetId];

  return createGridRendererLayoutMetrics(rows, cols, activeSheet, zoom);
}

export function createGridRendererLayoutKeyFromSession(
  session: GridRendererSession,
  zoom: number = 1,
): string {
  const { cols, rows } = getGridRendererGridSizeFromSession(session);
  const { activeSheetId } = session.getState();
  const activeSheet = session.grid.getDocumentState().sheets[activeSheetId];

  return JSON.stringify({
    activeSheetId,
    cols,
    rows,
    columnWidths: activeSheet?.columnWidths ?? {},
    filteredRows: activeSheet?.filteredRows ?? {},
    hiddenColumns: activeSheet?.hiddenColumns ?? {},
    hiddenRows: activeSheet?.hiddenRows ?? {},
    rowGroups: activeSheet?.rowGroups ?? [],
    columnGroups: activeSheet?.columnGroups ?? [],
    rowHeights: activeSheet?.rowHeights ?? {},
    zoom,
  });
}

function scaleGridDimensionRecord(
  values: Record<number, number> | undefined,
  zoom: number,
): Record<number, number> | undefined {
  if (!values || zoom === 1) return values;
  return Object.fromEntries(
    Object.entries(values).map(([index, value]) => [index, value * zoom]),
  ) as Record<number, number>;
}

export function createGridRendererWindowStateInputFromSession(
  session: GridRendererSession,
  {
    chrome = DEFAULT_GRID_RENDER_SURFACE_CHROME,
    cols,
    layout,
    onViewportChange,
    overscan = DEFAULT_GRID_RENDER_WINDOW_OVERSCAN,
    rows,
    splitPane,
    splitPaneSheetId,
  }: CreateGridRendererWindowStateInputFromSessionOptions,
): GridRendererWindowStateInput {
  const gridSize = getGridRendererGridSizeFromSession(session);
  const resolvedLayout = layout ?? createGridRendererLayoutFromSession(session);
  const { activeSheetId } = session.getState();

  return {
    activeSheetId,
    chrome,
    cols: cols ?? gridSize.cols,
    freeze: createGridRendererFreezeFromSession(session, resolvedLayout),
    layout: resolvedLayout,
    onViewportChange,
    overscan,
    rows: rows ?? gridSize.rows,
    splitPane,
    splitPaneSheetId,
  };
}

export function syncGridRendererWindowState(
  viewportRuntime: GridRendererWindowViewportRuntime,
  input: GridRendererWindowStateInput,
): GridRendererWindowState {
  return viewportRuntime.syncWindowState(input);
}

export function createGridRendererInputFromSession<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
  TFilterMenu = unknown,
>(
  session: GridRendererSessionWithCells<TReadModel, TReadContext>,
  input: CreateGridRendererInputFromSessionOptions<
    TReadModel,
    TReadContext,
    TFilterTarget,
    TSort,
    TFilterMenu
  >,
): GridRendererInput<
  TReadModel,
  TReadContext,
  TFilterTarget,
  TSort,
  TFilterMenu
> {
  const cellsSource = createGridRendererCellsSourceFromSession(session);
  const cellReadContext = cellsSource.reader.createReadContext();
  const { activeSheetId } = session.getState();
  const activeSheet = session.grid.getDocumentState().sheets[activeSheetId];
  const pageViewMode = input.pageViewMode ?? "normal";

  return createGridRendererInput({
    ...input,
    borderOverlayKeys: createGridRendererBorderOverlayKeysFromSession(session),
    cells: {
      cellSource: createGridRendererCellSource(
        input.layout,
        cellsSource,
        input.zoom,
        input.showFormulas,
      ),
    },
    clipboard: createGridRendererClipboardFromSession(session),
    fill: createGridRendererFillFromSession(session),
    freeze: input.gridWindow.renderTransaction.freeze,
    headers: createGridRendererHeadersFromSession(session),
    pageLayout: createGridRendererPageLayoutFromSession(
      session,
      input.layout,
      pageViewMode,
    ),
    referenceHighlights: createGridRendererReferenceHighlightsFromSession(session),
    showGridlines: activeSheet?.showGridlines !== false,
    sheetOverlays: createGridRendererSheetOverlaysFromSession<
      TFilterTarget,
      TSort,
      TFilterMenu
    >(
      session,
      input.gridWindow,
      input.layout,
      (bounds) => cellsSource.reader.getCellReadModels(bounds, {
        context: cellReadContext,
      }),
    ),
    tables: createGridRendererTablesFromSession(session),
  });
}

function createGridRendererPageLayoutFromSession(
  session: GridRendererSession,
  layout: GridLayoutMetrics,
  mode: GridPageViewMode,
): GridPageLayoutViewModel {
  if (mode === "normal") {
    return createGridPageLayoutViewModel({ layout, mode, sheet: null });
  }

  const { activeSheetId } = session.getState();
  const documentRevision = session.grid.getDocumentRevision();
  let cached = gridRendererPageLayoutCache.get(session);
  if (
    !cached
    || cached.activeSheetId !== activeSheetId
    || cached.documentRevision !== documentRevision
    || cached.layout !== layout
  ) {
    cached = {
      activeSheetId,
      documentRevision,
      layout,
      models: {},
    };
    gridRendererPageLayoutCache.set(session, cached);
  }

  const cachedModel = cached.models[mode];
  if (cachedModel) return cachedModel;

  const siblingModel = cached.models[mode === "page-layout"
    ? "page-break-preview"
    : "page-layout"];
  const model = siblingModel
    ? { ...siblingModel, mode }
    : createGridPageLayoutViewModel({
        layout,
        mode,
        sheet: session.printing?.getPageLayoutReadModel(),
      });
  cached.models[mode] = model;
  return model;
}

export function createGridRendererCellsSourceFromSession<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
>(
  session: GridRendererSessionWithCells<TReadModel, TReadContext>,
): GridRendererSessionCellsSource<TReadModel, TReadContext> {
  const renderKey = createGridRendererRenderKeyFromSession(session);
  const cachedSource = gridRendererCellsSourceCache.get(session);
  if (cachedSource?.renderKey === renderKey) {
    return cachedSource.source as GridRendererSessionCellsSource<
      TReadModel,
      TReadContext
    >;
  }

  const context = session.grid.createCellReadContext();
  const readModelsByBounds = new Map<string, readonly TReadModel[]>();
  const readModelsByCell = new Map<string, TReadModel>();
  let readModelSessionState = getGridRendererCellSessionCacheKey(session);

  const syncSessionReadCache = () => {
    const nextState = getGridRendererCellSessionCacheKey(session);
    if (
      nextState.activeSheetId === readModelSessionState.activeSheetId
      && nextState.editingCell === readModelSessionState.editingCell
      && nextState.editingSheetId === readModelSessionState.editingSheetId
    ) {
      return;
    }
    readModelSessionState = nextState;
    readModelsByBounds.clear();
    readModelsByCell.clear();
  };

  const trimReadCache = (incomingCellCount: number = 1) => {
    if (
      readModelsByCell.size + incomingCellCount
      < MAX_GRID_RENDERER_CELL_READ_CACHE_SIZE
    ) {
      return;
    }
    readModelsByBounds.clear();
    readModelsByCell.clear();
  };

  const source: GridRendererSessionCellsSource<TReadModel, TReadContext> = {
    reader: {
      createReadContext: () => context,
      getCellReadModel: (row, col, options) => {
        syncSessionReadCache();
        const key = `${row}:${col}`;
        const cached = readModelsByCell.get(key);
        if (cached) return cached;
        const model = session.grid.getCellReadModel(row, col, options);
        trimReadCache();
        readModelsByCell.set(key, model);
        return model;
      },
      getCellReadModels: (bounds, options) => {
        syncSessionReadCache();
        const key = [
          bounds.topLeft.row,
          bounds.topLeft.col,
          bounds.bottomRight.row,
          bounds.bottomRight.col,
        ].join(":");
        const cached = readModelsByBounds.get(key);
        if (cached) return cached;

        const models = session.grid.getCellReadModels(bounds, options);
        trimReadCache(models.length);
        if (
          readModelsByBounds.size
          >= MAX_GRID_RENDERER_CELL_READ_BATCH_CACHE_SIZE
        ) {
          const oldestKey = readModelsByBounds.keys().next().value;
          if (oldestKey !== undefined) readModelsByBounds.delete(oldestKey);
        }
        readModelsByBounds.set(key, models);
        for (const model of models) {
          readModelsByCell.set(
            `${model.bounds.topLeft.row}:${model.bounds.topLeft.col}`,
            model,
          );
        }
        return models;
      },
    },
    resolveCellDisplay: session.grid.createCellDisplayResolver(),
    resolveCellTextAlign: (cell) => session.grid.getCellDisplayTextAlign(cell),
    resolveCellTextColor: (cell, display) =>
      session.grid.getCellDisplayTextColor(cell, display),
    renderKey,
  };

  gridRendererCellsSourceCache.set(session, {
    renderKey,
    source,
  });
  return source;
}

function getGridRendererCellSessionCacheKey(
  session: GridRendererSession,
): Pick<
  GridRendererSessionState,
  "activeSheetId" | "editingCell" | "editingSheetId"
> {
  const { activeSheetId, editingCell, editingSheetId } = session.getState();
  return {
    activeSheetId,
    editingCell,
    editingSheetId,
  };
}

export function createGridRendererRenderKeyFromSession(
  session: GridRendererSession,
): string {
  const { activeSheetId, editingCell, editingSheetId } = session.getState();

  return JSON.stringify({
    activeSheetId,
    documentRevision: session.grid.getDocumentRevision(),
    editingCell,
    editingSheetId,
  });
}

export function createGridRendererBorderOverlayKeysFromSession(
  session: GridRendererSession,
): BorderOverlayKeys {
  return getGridRendererDocumentSections(session).borderOverlayKeys;
}

export function createGridRendererClipboardFromSession(
  session: GridRendererSession,
): GridFrameClipboardModel {
  const {
    activeSheetId,
    clipboard,
    clipboardMode,
    clipboardOverlayVisible,
  } = session.getState();

  return {
    activeSheetId,
    clipboard,
    clipboardMode,
    showClipboardOverlay: clipboardOverlayVisible,
  };
}

export function createGridRendererFillFromSession(
  session: GridRendererSession,
): GridFrameFillModel {
  const { editingCell, selection } = session.getState();

  return {
    editingCell,
    selection,
    spillAnchor: getSelectionSpillAnchor(session),
  };
}

export function createGridRendererHeadersFromSession(
  session: GridRendererSession,
): SelectionState {
  return session.getState().selection;
}

export function createGridRendererReferenceHighlightsFromSession(
  session: GridRendererSession,
): GridFrameReferenceHighlightModel {
  const { activeSheetId, editingSheetId } = session.getState();
  const { sheets } = session.grid.getDocumentState();

  return {
    activeSheetName: sheets[activeSheetId]?.name,
    editingSheetName: editingSheetId
      ? sheets[editingSheetId]?.name
      : sheets[activeSheetId]?.name,
    formulaRefs: session.grid.getActiveReferenceHighlights(),
  };
}

export function createGridRendererSheetOverlaysFromSession<
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
  TFilterMenu = unknown,
>(
  session: GridRendererSession,
  gridWindow: CreateGridRendererInput<
    CanvasCellSourceReadModel,
    unknown,
    TFilterTarget,
    TSort,
    TFilterMenu
  >["gridWindow"],
  layout?: GridLayoutMetrics,
  readCellModels?: (
    bounds: RectBounds,
  ) => readonly CanvasCellSourceReadModel[],
): GridRendererInputSheetOverlays<TFilterTarget, TSort, TFilterMenu> {
  const { renderTransaction, visibleWindow } = gridWindow;
  const activeFilterHeaderMenuSource = session.filters.getActiveHeaderMenuSource();
  const filterHeaderModels = filterGridRendererHeaderModelsForVisiblePanes(
    session.filters.getHeaderModels(),
    renderTransaction.freeze.frozenColumns,
    visibleWindow.colStart,
    visibleWindow.colEnd,
  );

  const checkboxes = createGridRendererCheckboxesFromSession(
    session,
    gridWindow,
    layout,
    readCellModels,
  );
  return {
    cellEditor: createGridRendererCellEditorOverlayFromSession(session),
    ...(checkboxes.length > 0 ? { checkboxes } : {}),
    dataValidationDropdown: createGridRendererDataValidationDropdownFromSession(session),
    filterHeader: {
      activeMenuSource:
        activeFilterHeaderMenuSource as
          | GridFilterHeaderMenuSource<TFilterTarget>
          | null,
      commands: createFilterHeaderMenuCommandModel(session),
      headers: filterHeaderModels as readonly GridFilterHeaderModel<
        TFilterTarget,
        TSort
      >[],
      menu: activeFilterHeaderMenuSource
        ? session.filters.getTargetHeaderMenuModel(
          activeFilterHeaderMenuSource.target,
          activeFilterHeaderMenuSource.col,
        ) as TFilterMenu | null
        : null,
    },
    outlineControls: {
      rowGroups: session.grid.getDocumentState().sheets[
        session.getState().activeSheetId
      ]?.rowGroups ?? [],
      columnGroups: session.grid.getDocumentState().sheets[
        session.getState().activeSheetId
      ]?.columnGroups ?? [],
    },
    pivotTable: session.pivotTables?.getGridOverlayReadModel({
      windows: (renderTransaction.cellPanes ?? []).map((pane) => ({
        topLeft: {
          row: pane.window.rowStart,
          col: pane.window.colStart,
        },
        bottomRight: {
          row: pane.window.rowEnd,
          col: pane.window.colEnd,
        },
      })),
    }) ?? null,
    sheetObjects: createGridRendererSheetObjectsOverlayFromSession(session),
    tableTotalRow: {
      createCommandModel: (tableId, columnIndex) => ({
        createSetTotalCommand: (totalFunction) =>
          session.tables.createSetColumnTotalCommand(
            tableId,
            columnIndex,
            totalFunction,
          ),
        dispatchCommand: (command) =>
          session.tables.dispatchTotalRowCommand(command),
      }),
    },
  };
}

function createGridRendererCheckboxesFromSession(
  session: GridRendererSession,
  gridWindow: CreateGridRendererInput<
    CanvasCellSourceReadModel,
    unknown
  >["gridWindow"],
  layout?: GridLayoutMetrics,
  readCellModels: (
    bounds: RectBounds,
  ) => readonly CanvasCellSourceReadModel[] = (bounds) =>
    session.grid.getCellReadModels(bounds),
): GridCheckboxOverlaySource[] {
  if (!layout) return [];
  const sources: GridCheckboxOverlaySource[] = [];
  const seen = new Set<string>();
  for (const pane of gridWindow.renderTransaction.cellPanes) {
    const models = readCellModels({
      topLeft: { row: pane.window.rowStart, col: pane.window.colStart },
      bottomRight: { row: pane.window.rowEnd, col: pane.window.colEnd },
    });
    for (const model of models) {
      const checkbox = model.checkbox;
      if (!checkbox || checkbox.state === "invalid" || model.isEditing) continue;
      const key = `${checkbox.sheetId}:${checkbox.coord.row}:${checkbox.coord.col}:${pane.frozenColumns ? "x" : ""}${pane.frozenRows ? "y" : ""}`;
      if (seen.has(key)) continue;
      const cellRect = getCellLayoutRect(layout, checkbox.coord);
      if (!cellRect) continue;
      seen.add(key);
      sources.push({
        cellRect,
        readModel: checkbox,
        stickyX: pane.frozenColumns,
        stickyY: pane.frozenRows,
      });
    }
  }
  return sources;
}

export function createGridRendererDataValidationDropdownFromSession(
  session: GridRendererSession,
): GridDataValidationDropdownOverlaySource | null {
  if (!session.dataValidation) return null;
  const { activeSheetId, editingCell, selection } = session.getState();
  if (editingCell) return null;
  const readModel = session.dataValidation.getDropdownReadModel(
    activeSheetId,
    selection.activeCell,
  );
  return readModel ? { readModel } : null;
}

function createGridRendererSheetObjectsOverlayFromSession(
  session: GridRendererSession,
) {
  const sheetObjects = session.sheetObjects;
  if (!sheetObjects) {
    return {
      objects: [],
      chartViewModelByObjectId: {},
      pivotChartReadModelByObjectId: {},
      selectedObjectId: null,
      slicerReadModelByObjectId: {},
    };
  }
  const readModel = sheetObjects.getReadModel();
  const chartViewModelByObjectId = Object.fromEntries(
    readModel.objects.flatMap((object) => {
      if (object.kind !== "chart") return [];
      const displayFormat = sheetObjects.getChartValueDisplayFormat(object.id);
      return [[
        object.id,
        createChartPointRenderViewModel({
          chart: object.chart,
          data: readModel.chartDataByObjectId[object.id] ?? null,
          fallbackTitle: object.name,
          formatAxisValue: (value, numberFormat) =>
            sheetObjects.formatChartValue(value, numberFormat),
          ...(displayFormat
            ? {
                formatValue: (value: number) =>
                  sheetObjects.formatChartValue(value, displayFormat),
              }
            : {}),
        }),
      ]];
    }),
  );
  const slicerReadModelByObjectId = Object.fromEntries(
    readModel.objects.flatMap((object) => {
      if (object.kind !== "slicer") return [];
      const slicerReadModel = sheetObjects.getPivotSlicerReadModel(object.id);
      return slicerReadModel ? [[object.id, slicerReadModel]] : [];
    }),
  );
  const pivotChartReadModelByObjectId = Object.fromEntries(
    readModel.objects.flatMap((object) => {
      if (object.kind !== "chart") return [];
      const pivotChartReadModel = sheetObjects.getPivotChartReadModel(object.id);
      return pivotChartReadModel ? [[object.id, pivotChartReadModel]] : [];
    }),
  );
  return {
    commands: {
      createDeleteCommand: (objectId: string) => ({
        kind: "deleteSheetObject",
        objectId,
      }),
      createDuplicateCommand: (objectId: string) => ({
        kind: "duplicateSheetObject",
        objectId,
      }),
      createSelectCommand: (objectId: string | null) => ({
        kind: "selectSheetObject",
        objectId,
      }),
      createUpdateAnchorCommand: (
        objectId: string,
        anchor: SheetObjectAnchor,
      ) => ({
        anchor,
        kind: "updateSheetObjectAnchor",
        objectId,
      }),
      dispatchCommand: (command: unknown) =>
        sheetObjects.dispatchCommand(command),
      dispatchCommandAsync: (command: unknown) =>
        sheetObjects.dispatchCommandAsync?.(command)
        ?? Promise.resolve({
          ok: true as const,
          changed: sheetObjects.dispatchCommand(command),
        }),
    },
    chartViewModelByObjectId,
    objects: readModel.objects,
    pivotChartReadModelByObjectId,
    selectedObjectId: readModel.selectedObjectId,
    slicerReadModelByObjectId,
  };
}

export function createGridRendererCellEditorOverlayFromSession(
  session: GridRendererSession,
): GridCellEditorOverlaySource | null {
  const { activeSheetId, editingCell, editingSheetId } = session.getState();
  if (!editingCell || activeSheetId !== editingSheetId) return null;

  const readModel = session.grid.getCellReadModel(
    editingCell.row,
    editingCell.col,
    { sheetId: editingSheetId },
  );

  return {
    bounds: readModel.bounds,
    cell: readModel.cell,
    editingCell: { ...editingCell },
    formulaAssist: createGridRendererCellEditorFormulaAssistFromSession(session),
    sheetId: editingSheetId,
  };
}

export function createGridRendererCellEditorFormulaAssistFromSession(
  session: GridRendererSession,
) {
  const {
    autocompleteIndex,
    signatureOptionIndex,
  } = session.editor.getFormulaAssistState();

  return createGridCellEditorFormulaAssistViewModel({
    argumentSeparator: session.editor.getFormulaArgumentSeparator(),
    autocompleteIndex,
    getAutocompleteResult: () => session.editor.getFormulaAutocompleteResult(),
    getFormulaRefs: () => session.editor.getFormulaRefs(),
    getRefTextSegments: (refs) => session.editor.getFormulaRefTextSegments(refs),
    getSignatureHelpResult: () => session.editor.getFormulaSignatureHelpResult(),
    resolveSignatureOptionIndex: (help, preferredIndex) =>
      session.editor.resolveFormulaSignatureOptionIndex(help, preferredIndex),
    signatureOptionIndex,
  });
}

function createFilterHeaderMenuCommandModel(
  session: GridRendererSession,
): GridFilterHeaderMenuCommandModel {
  const openMenuForButton = (
    button: GridFilterHeaderButtonViewModel,
  ) => {
    session.filters.setActiveHeaderMenuSource({
      col: button.col,
      target: button.target,
    });
  };

  return {
    closeMenu: () => {
      session.filters.clearActiveHeaderMenuSource();
    },
    dispatchCommand: (command) => session.filters.dispatchHeaderMenuCommand(
      command,
    ),
    openMenuForButton,
    toggleMenuForButton: (button) => {
      const activeSource = session.filters.getActiveHeaderMenuSource();
      if (
        activeSource
        && activeSource.col === button.col
        && getGridFilterHeaderTargetKey(activeSource.target)
          === button.targetKey
      ) {
        session.filters.clearActiveHeaderMenuSource();
        return;
      }

      openMenuForButton(button);
    },
  };
}

function filterGridRendererHeaderModelsForVisiblePanes(
  models: readonly GridFilterHeaderModel[],
  frozenColumns: number,
  scrolledColStart: number,
  scrolledColEnd: number,
): readonly GridFilterHeaderModel[] {
  return models
    .map((model) => ({
      ...model,
      columns: model.columns.filter((column) =>
        isGridRendererHeaderColumnInVisiblePane(
          column.col,
          frozenColumns,
          scrolledColStart,
          scrolledColEnd,
        )
      ),
    }))
    .filter((model) => model.columns.length > 0);
}

function isGridRendererHeaderColumnInVisiblePane(
  col: number,
  frozenColumns: number,
  scrolledColStart: number,
  scrolledColEnd: number,
): boolean {
  return (
    (frozenColumns > 0 && col >= 0 && col < frozenColumns)
    || (col >= scrolledColStart && col <= scrolledColEnd)
  );
}

export function createGridRendererTablesFromSession(
  session: GridRendererSession,
): GridRendererInputTables {
  const { activeSheetId, editingCell, selection } = session.getState();

  return {
    activeCell: selection.activeCell,
    activeSheetId,
    editingCell,
    tables: getGridRendererDocumentSections(session).tables,
  };
}

function getGridRendererDocumentSections(
  session: GridRendererSession,
): {
  borderOverlayKeys: BorderOverlayKeys;
  tables: GridRendererInputTables["tables"];
} {
  const { activeSheetId } = session.getState();
  const documentRevision = session.grid.getDocumentRevision();
  const cached = gridRendererDocumentSectionsCache.get(session);
  if (
    cached
    && cached.activeSheetId === activeSheetId
    && cached.documentRevision === documentRevision
  ) {
    return cached;
  }

  const document = session.grid.getDocumentState();
  const activeSheet = document.sheets[activeSheetId];
  const next = {
    activeSheetId,
    borderOverlayKeys: {
      borderEdgesKey: JSON.stringify(activeSheet?.borderEdges ?? {}),
      filteredRowsKey: JSON.stringify(activeSheet?.filteredRows ?? {}),
      hiddenColumnsKey: JSON.stringify({
        ...(activeSheet?.hiddenColumns ?? {}),
        ...getWorksheetOutlineHiddenMap(activeSheet?.columnGroups),
      }),
      hiddenRowsKey: JSON.stringify({
        ...(activeSheet?.hiddenRows ?? {}),
        ...getWorksheetOutlineHiddenMap(activeSheet?.rowGroups),
      }),
      mergesKey: JSON.stringify(activeSheet?.merges ?? {}),
    },
    documentRevision,
    tables: Object.values(document.tables).filter(
      (table) => table.sheetId === activeSheetId,
    ),
  };
  gridRendererDocumentSectionsCache.set(session, next);
  return next;
}

function getSelectionSpillAnchor(
  session: GridRendererSession,
): SelectionOverlaySpillAnchor | null {
  const { activeSheetId, selection } = session.getState();
  const { activeCell } = selection;
  const activeCellData = session.grid.getStoredCellData(
    activeCell.row,
    activeCell.col,
    activeSheetId,
  );
  const spillAnchorCoord = activeCellData?.spill?.kind === "anchor"
    ? activeCell
    : activeCellData?.spill?.kind === "child"
      ? activeCellData.spill.anchor
      : null;
  if (!spillAnchorCoord) return null;

  const spillAnchorCell = areCellCoordsEqual(spillAnchorCoord, activeCell)
    ? activeCellData
    : session.grid.getStoredCellData(
        spillAnchorCoord.row,
        spillAnchorCoord.col,
        activeSheetId,
      );
  const spillAnchorState = spillAnchorCell?.spill?.kind === "anchor"
    ? spillAnchorCell.spill
    : null;
  if (!spillAnchorState) return null;

  return {
    coord: { ...spillAnchorCoord },
    state: {
      height: spillAnchorState.height,
      width: spillAnchorState.width,
    },
  };
}

function areCellCoordsEqual(left: CellCoord, right: CellCoord): boolean {
  return left.row === right.row && left.col === right.col;
}
