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
  CellData,
  SelectionState,
  SpreadsheetTable,
  SpreadsheetTableTotalFunction,
  Worksheet,
} from "@msheet/core/types";
import type { RectBounds } from "@msheet/core/bounds";
import type { DateOrderPreference } from "@msheet/core/temporal";
import type { BorderOverlayKeys } from "./border-overlay";
import {
  createGridCellEditorFormulaAssistViewModel,
  type GridCellEditorFormulaAutocompleteResult,
  type GridCellEditorFormulaRef,
  type GridCellEditorFormulaRefTextSegment,
  type GridCellEditorOverlaySource,
  type GridCellEditorFormulaSignatureHelpResult,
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
import type { ReferenceHighlight } from "./overlay-commands";
import type { SelectionOverlaySpillAnchor } from "./selection-overlay";
import type {
  CanvasCellSourceReader,
  CanvasCellSourceReadModel,
} from "./sheet-canvas-cell-model";
import type { GridTableTotalRowOverlayCommandModel } from "./table-total-row-overlay-view-model";
import type {
  GridRuntimeWindowState,
} from "./grid-runtime";
import {
  DEFAULT_GRID_RENDER_SURFACE_CHROME,
  getFreezePaneMetrics,
  type FreezePaneMetrics,
  type RenderSurfaceChrome,
} from "./transaction";

export const DEFAULT_GRID_RENDER_WINDOW_OVERSCAN: LayoutOverscan = {
  x: 240,
  y: 96,
};

export interface GridRendererSessionClipboard {
  bounds: RectBounds;
  sourceSheetId: string;
}

export interface GridRendererSessionState {
  activeSheetId: string;
  clipboard: GridRendererSessionClipboard | null;
  clipboardMode: "copy" | "cut" | null;
  clipboardOverlayVisible: boolean;
  editorSelectionEnd: number;
  editorSelectionStart: number;
  editingCell: CellCoord | null;
  editingSheetId: string | null;
  selection: SelectionState;
}

export interface GridRendererSessionDocumentState {
  sheets: Readonly<Record<string, Worksheet>>;
  tables: Readonly<Record<string, SpreadsheetTable>>;
}

export interface GridRendererSessionDisplaySettings {
  dateOrderPreference: DateOrderPreference;
  decimalSeparator: string;
  functionLanguage: string;
  locale: string;
  thousandsSeparator: string;
}

export interface GridRendererSessionGridSize {
  cols: number;
  rows: number;
}

export interface GridRendererSessionKeyInput {
  alt?: boolean;
  ctrl?: boolean;
  key: string;
  meta?: boolean;
  shift?: boolean;
}

export interface GridRendererSessionClipboardSelectionData {
  payload: unknown | null;
  text: string;
}

export type GridRendererSessionClipboardPayload = any;

export interface GridRendererSessionClipboardApi {
  copy: () => void;
  copySelectionAsTSV: () => string;
  cut: () => void;
  getMimeType: () => string;
  getPayload: () => GridRendererSessionClipboardPayload | null;
  paste: () => void;
  pastePayload: (payload: GridRendererSessionClipboardPayload) => void;
  pasteText: (text: string) => void;
}

export type GridRendererSessionInvalidationListener = () => void;

export interface GridRendererInteractionSession {
  focusEditor: (start?: number, end?: number) => void;
  focusGrid: () => void;
  handleGridKey: (input: GridRendererSessionKeyInput) => boolean;
  pointerDownOnCell: (
    coord: CellCoord,
    shift?: boolean,
    additive?: boolean,
  ) => void;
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

export interface GridRendererSessionFilters {
  clearActiveHeaderMenuSource: () => void;
  dispatchHeaderMenuCommand: (command: unknown) => boolean;
  getActiveHeaderMenuSource: () => GridRendererSessionFilterHeaderMenuInput | null;
  getHeaderModels: (
    visibleColStart: number,
    visibleColEnd: number,
  ) => readonly GridFilterHeaderModel[];
  getTargetHeaderMenuModel: (
    target: GridFilterHeaderTarget,
    col: number,
  ) => unknown | null;
  setActiveHeaderMenuSource: (
    source: GridRendererSessionFilterHeaderMenuInput | null,
  ) => void;
}

export interface GridRendererSessionStructural {
  setColumnWidth: (col: number, width: number) => void;
  setRowHeight: (row: number, height: number) => void;
}

export interface GridRendererSessionCellReadModel {
  bounds: RectBounds;
  cell: CellData | undefined;
}

export interface GridRendererSessionCellDisplay {
  color?: string;
  text: string;
}

export type GridRendererSessionCellDisplayResolver =
  (cell: CellData | undefined) => GridRendererSessionCellDisplay;

export type GridRendererSessionCellTextAlign = "left" | "center" | "right";

export interface GridRendererSessionCellReadOptions<TReadContext = any> {
  context?: TReadContext;
  resolveMergeAnchor?: boolean;
  sheetId?: string;
}

export interface GridRendererSessionFormulaAssistState {
  autocompleteIndex: number;
  signatureOptionIndex: number;
}

export interface GridRendererSessionEditor {
  doubleClickCell: (coord: CellCoord) => void;
  getFormulaArgumentSeparator: () => string;
  getFormulaAssistState: () => GridRendererSessionFormulaAssistState;
  getFormulaAutocompleteResult: () => GridCellEditorFormulaAutocompleteResult | null;
  getFormulaRefs: () => readonly GridCellEditorFormulaRef[];
  getFormulaRefTextSegments: (
    refs: readonly GridCellEditorFormulaRef[],
  ) => readonly GridCellEditorFormulaRefTextSegment[];
  getFormulaSignatureHelpResult: () => GridCellEditorFormulaSignatureHelpResult | null;
  isFormulaMode: () => boolean;
  resolveFormulaSignatureOptionIndex: (
    help: GridCellEditorFormulaSignatureHelpResult,
    preferredIndex?: number,
    input?: string,
  ) => number | null;
}

export interface GridRendererSession {
  getActiveReferenceHighlights: () => readonly ReferenceHighlight[];
  clipboard: GridRendererSessionClipboardApi;
  copy: () => void;
  copySelectionAsTSV: () => string;
  cut: () => void;
  editor: GridRendererSessionEditor;
  autofillSelectionTo: (target: CellCoord) => void;
  filters: GridRendererSessionFilters;
  structural: GridRendererSessionStructural;
  getAutofillPlan: (target: CellCoord) => { expanded: RectBounds } | null;
  getClipboardMimeType: () => string;
  getClipboardPayload: () => GridRendererSessionClipboardPayload | null;
  resizeTable: (
    tableIdOrName: string,
    bounds: RectBounds,
  ) => SpreadsheetTable | null;
  getTableTotalRowCommandModel: (
    tableId: string,
    columnIndex: number,
  ) => GridTableTotalRowOverlayCommandModel<SpreadsheetTableTotalFunction>;
  createCellDisplayResolver: () => GridRendererSessionCellDisplayResolver;
  createCellReadContext: () => unknown;
  getCellDisplayTextAlign: (
    cell: CellData | undefined,
  ) => GridRendererSessionCellTextAlign;
  getCellDisplayTextColor: (
    cell: CellData | undefined,
    display?: GridRendererSessionCellDisplay,
  ) => string;
  getDisplaySettings: () => GridRendererSessionDisplaySettings;
  getDocumentState: () => GridRendererSessionDocumentState;
  getGridSize: () => GridRendererSessionGridSize;
  getCellReadModel: (
    row: number,
    col: number,
    options?: GridRendererSessionCellReadOptions,
  ) => GridRendererSessionCellReadModel;
  getCellReadModels: (
    bounds: RectBounds,
    options?: GridRendererSessionCellReadOptions,
  ) => readonly GridRendererSessionCellReadModel[];
  getState: () => GridRendererSessionState;
  getStoredCellData: (
    row: number,
    col: number,
    sheetId?: string,
  ) => CellData | undefined;
  paste: () => void;
  pasteClipboardPayload: (payload: GridRendererSessionClipboardPayload) => void;
  pasteText: (text: string) => void;
  extendColumnHeaderSelection: (col: number, rows: number) => boolean;
  extendRowHeaderSelection: (row: number, cols: number) => boolean;
  prepareBodyContextMenuSelection: (coord: CellCoord, selected: boolean) => boolean;
  prepareColumnHeaderContextMenuSelection: (col: number, rows: number) => boolean;
  prepareRowHeaderContextMenuSelection: (row: number, cols: number) => boolean;
  selectAllHeaders: (rows: number, cols: number) => boolean;
  selectColumnHeader: (
    col: number,
    rows: number,
    shift?: boolean,
    additive?: boolean,
  ) => boolean;
  selectRowHeader: (
    row: number,
    cols: number,
    shift?: boolean,
    additive?: boolean,
  ) => boolean;
  selectTableRange: (bounds: RectBounds, additive?: boolean) => boolean;
  setColumnWidth: (col: number, width: number) => void;
  setRowHeight: (row: number, height: number) => void;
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
    cell: CellData | undefined,
  ) => GridRendererSessionCellTextAlign;
  resolveCellTextColor: (
    cell: CellData | undefined,
    display?: GridRendererSessionCellDisplay,
  ) => string;
  renderKey: string;
}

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

export type GridRendererSessionWithCells<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> = Omit<
  GridRendererSession,
  "createCellReadContext" | "getCellReadModel" | "getCellReadModels"
> & GridRendererSessionCellReadProvider<TReadModel, TReadContext>;

export type GridRendererSessionLayoutSheet =
  Pick<
    Worksheet,
    "columnWidths" | "rowHeights" | "hiddenColumns" | "hiddenRows" | "filteredRows"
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
}

export interface GridRendererWindowStateInput {
  chrome: RenderSurfaceChrome;
  cols: number;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  onViewportChange?: () => void;
  overscan?: LayoutOverscan;
  rows: number;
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
  | "referenceHighlights"
  | "sheetOverlays"
  | "tables"
  | "tableResizePreview"
>;

export interface GridRendererSessionFilterHeaderMenuInput<
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
> {
  col: number;
  target: TFilterTarget;
}

export function createGridRendererFreezeFromSession(
  session: GridRendererSession,
  layout: GridLayoutMetrics,
): FreezePaneMetrics {
  const { activeSheetId } = session.getState();
  const activeSheet = session.getDocumentState().sheets[activeSheetId];

  return getFreezePaneMetrics(layout, {
    frozenColumns: activeSheet?.frozenColumns ?? 0,
    frozenRows: activeSheet?.frozenRows ?? 0,
  });
}

export function getGridRendererGridSizeFromSession(
  session: GridRendererSession,
): GridRendererSessionGridSize {
  const { cols, rows } = session.getGridSize();

  return {
    cols: Math.max(0, cols),
    rows: Math.max(0, rows),
  };
}

export function createGridRendererLayoutMetrics(
  rows: number,
  cols: number,
  sheet: GridRendererSessionLayoutSheet,
): GridLayoutMetrics {
  const effectiveHiddenRows = {
    ...(sheet?.hiddenRows ?? {}),
    ...(sheet?.filteredRows ?? {}),
  };

  return buildGridLayoutMetrics({
    rows,
    cols,
    columnWidths: sheet?.columnWidths,
    rowHeights: sheet?.rowHeights,
    hiddenColumns: sheet?.hiddenColumns,
    hiddenRows: effectiveHiddenRows,
    defaultColumnWidth: DEFAULT_COL_WIDTH,
    defaultRowHeight: DEFAULT_ROW_HEIGHT,
  });
}

export function createGridRendererLayoutFromSession(
  session: GridRendererSession,
): GridLayoutMetrics {
  const { cols, rows } = getGridRendererGridSizeFromSession(session);
  const { activeSheetId } = session.getState();
  const activeSheet = session.getDocumentState().sheets[activeSheetId];

  return createGridRendererLayoutMetrics(rows, cols, activeSheet);
}

export function createGridRendererLayoutKeyFromSession(
  session: GridRendererSession,
): string {
  const { cols, rows } = getGridRendererGridSizeFromSession(session);
  const { activeSheetId } = session.getState();
  const activeSheet = session.getDocumentState().sheets[activeSheetId];

  return JSON.stringify({
    activeSheetId,
    cols,
    rows,
    columnWidths: activeSheet?.columnWidths ?? {},
    filteredRows: activeSheet?.filteredRows ?? {},
    hiddenColumns: activeSheet?.hiddenColumns ?? {},
    hiddenRows: activeSheet?.hiddenRows ?? {},
    rowHeights: activeSheet?.rowHeights ?? {},
  });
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
  }: CreateGridRendererWindowStateInputFromSessionOptions,
): GridRendererWindowStateInput {
  const gridSize = getGridRendererGridSizeFromSession(session);
  const resolvedLayout = layout ?? createGridRendererLayoutFromSession(session);

  return {
    chrome,
    cols: cols ?? gridSize.cols,
    freeze: createGridRendererFreezeFromSession(session, resolvedLayout),
    layout: resolvedLayout,
    onViewportChange,
    overscan,
    rows: rows ?? gridSize.rows,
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
  return createGridRendererInput({
    ...input,
    borderOverlayKeys: createGridRendererBorderOverlayKeysFromSession(session),
    cells: {
      cellSource: createGridRendererCellSource(
        input.layout,
        createGridRendererCellsSourceFromSession(session),
      ),
    },
    clipboard: createGridRendererClipboardFromSession(session),
    fill: createGridRendererFillFromSession(session),
    freeze: input.gridWindow.renderTransaction.freeze,
    headers: createGridRendererHeadersFromSession(session),
    referenceHighlights: createGridRendererReferenceHighlightsFromSession(session),
    sheetOverlays: createGridRendererSheetOverlaysFromSession<
      TFilterTarget,
      TSort,
      TFilterMenu
    >(session, input.gridWindow),
    tables: createGridRendererTablesFromSession(session),
  });
}

export function createGridRendererCellsSourceFromSession<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
>(
  session: GridRendererSessionWithCells<TReadModel, TReadContext>,
): GridRendererSessionCellsSource<TReadModel, TReadContext> {
  return {
    reader: {
      createReadContext: () => session.createCellReadContext(),
      getCellReadModel: (row, col, options) =>
        session.getCellReadModel(row, col, options),
      getCellReadModels: (bounds, options) =>
        session.getCellReadModels(bounds, options),
    },
    resolveCellDisplay: session.createCellDisplayResolver(),
    resolveCellTextAlign: (cell) => session.getCellDisplayTextAlign(cell),
    resolveCellTextColor: (cell, display) =>
      session.getCellDisplayTextColor(cell, display),
    renderKey: createGridRendererRenderKeyFromSession(session),
  };
}

export function createGridRendererRenderKeyFromSession(
  session: GridRendererSession,
): string {
  const { activeSheetId, editingCell, editingSheetId, selection } = session.getState();
  const { sheets, tables } = session.getDocumentState();
  const activeSheet = sheets[activeSheetId];

  return JSON.stringify({
    activeSheetId,
    cells: activeSheet?.cells ?? {},
    conditionalFormats: activeSheet?.conditionalFormats ?? [],
    editingCell,
    editingSheetId,
    merges: activeSheet?.merges ?? {},
    selection,
    tables: Object.values(tables)
      .filter((table) => table.sheetId === activeSheetId)
      .map((table) => ({
        id: table.id,
        name: table.name,
        range: table.range,
        hasHeaders: table.hasHeaders,
      })),
  });
}

export function createGridRendererBorderOverlayKeysFromSession(
  session: GridRendererSession,
): BorderOverlayKeys {
  const { activeSheetId } = session.getState();
  const activeSheet = session.getDocumentState().sheets[activeSheetId];

  return {
    borderEdgesKey: JSON.stringify(activeSheet?.borderEdges ?? {}),
    filteredRowsKey: JSON.stringify(activeSheet?.filteredRows ?? {}),
    hiddenColumnsKey: JSON.stringify(activeSheet?.hiddenColumns ?? {}),
    hiddenRowsKey: JSON.stringify(activeSheet?.hiddenRows ?? {}),
    mergesKey: JSON.stringify(activeSheet?.merges ?? {}),
  };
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
  const { sheets } = session.getDocumentState();

  return {
    activeSheetName: sheets[activeSheetId]?.name,
    editingSheetName: editingSheetId
      ? sheets[editingSheetId]?.name
      : sheets[activeSheetId]?.name,
    formulaRefs: session.getActiveReferenceHighlights(),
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
): GridRendererInputSheetOverlays<TFilterTarget, TSort, TFilterMenu> {
  const { renderTransaction, visibleWindow } = gridWindow;
  const visibleColStart = renderTransaction.freeze.frozenColumns > 0
    ? 0
    : visibleWindow.colStart;
  const activeFilterHeaderMenuSource = session.filters.getActiveHeaderMenuSource();

  return {
    cellEditor: createGridRendererCellEditorOverlayFromSession(session),
    filterHeader: {
      activeMenuSource:
        activeFilterHeaderMenuSource as
          | GridFilterHeaderMenuSource<TFilterTarget>
          | null,
      commands: createFilterHeaderMenuCommandModel(session),
      headers: session.filters.getHeaderModels(
        visibleColStart,
        visibleWindow.colEnd,
      ) as readonly GridFilterHeaderModel<TFilterTarget, TSort>[],
      menu: activeFilterHeaderMenuSource
        ? session.filters.getTargetHeaderMenuModel(
          activeFilterHeaderMenuSource.target,
          activeFilterHeaderMenuSource.col,
        ) as TFilterMenu | null
        : null,
    },
    tableTotalRow: {
      createCommandModel: (
        tableId,
        columnIndex,
      ) => session.getTableTotalRowCommandModel(tableId, columnIndex),
    },
  };
}

export function createGridRendererCellEditorOverlayFromSession(
  session: GridRendererSession,
): GridCellEditorOverlaySource | null {
  const { activeSheetId, editingCell, editingSheetId } = session.getState();
  if (!editingCell || activeSheetId !== editingSheetId) return null;

  const readModel = session.getCellReadModel(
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

export function createGridRendererTablesFromSession(
  session: GridRendererSession,
): GridRendererInputTables {
  const { activeSheetId, editingCell, selection } = session.getState();
  const { tables } = session.getDocumentState();

  return {
    activeCell: selection.activeCell,
    activeSheetId,
    editingCell,
    tables: Object.values(tables).filter((table) => table.sheetId === activeSheetId),
  };
}

function getSelectionSpillAnchor(
  session: GridRendererSession,
): SelectionOverlaySpillAnchor | null {
  const { activeSheetId, selection } = session.getState();
  const { activeCell } = selection;
  const activeCellData = session.getStoredCellData(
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
    : session.getStoredCellData(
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
