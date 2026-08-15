import type {
  CellCoord,
  SelectionState,
} from "@msheet/core/types";
import {
  getCellLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
  type LayoutOverscan,
} from "@msheet/grid-layout";
import {
  createGridVirtualScrollPointHost,
  getGridClientPoint,
  type GridClientPointHost,
  type GridClientRectHost,
  type GridVirtualScrollViewport,
} from "./grid-client-point";
import {
  createGridRendererRuntimeModel,
  createGridRendererRuntimeRootInteractionModel,
  createGridRendererRuntimeSurfaceInteractionModel,
  type GridRendererRuntimeRootInteractionInput,
  type GridRendererRuntimeRootInteractionModel,
  type GridRendererRuntimeContextMenuInput,
  type GridRendererRuntimeInput,
  type GridRendererRuntimeModel,
  type GridRendererRuntimeSurfaceInteractionInput,
  type GridRendererRuntimeSurfaceInteractionModel,
} from "./grid-renderer-runtime";
import {
  createGridRuntimePublication,
  type GridRuntimeRendererModelListener as RuntimeRendererModelListener,
  type GridRuntimeSheetOverlayModelListener as RuntimeSheetOverlayModelListener,
} from "./grid-runtime-publication";
import {
  type GridRuntimeEventListener,
  type GridRuntimeEventTarget,
  type GridRuntimeGlobalEventTargetProvider,
} from "./grid-runtime-event-target";
import {
  createGridRuntimeHostState,
  type GridRuntimeMountInput,
  type GridRuntimeSnapshot,
  type GridRuntimeStatus,
} from "./grid-runtime-host-state";
import {
  createGridRuntimeRepaintController,
  type GridRuntimeRepaintCancel,
  type GridRuntimeRepaintScheduler,
} from "./grid-runtime-repaint";
import {
  createGridRuntimeViewportController,
  getGridRuntimeViewportMeasurementHost,
  type GridRuntimeViewportFallbackSizeProvider,
} from "./grid-runtime-viewport";
import {
  createGridRendererLayoutFromSession,
  type GridRendererInteractionSession,
  type GridRendererInvalidationSource,
  type GridRendererSessionClipboardSelectionData,
  type GridRendererSessionKeyInput,
  type GridRendererSessionWithCells,
} from "./grid-renderer-session";
import {
  createGridRuntimeSessionRendererInput,
  resolveGridRuntimeSessionGridSize,
  resolveGridRuntimeSessionLayout,
  type GridRuntimeGridSize,
  type GridRuntimeSessionFrameLayoutCache,
} from "./grid-runtime-session-frame";
import {
  createGridHeaderController,
  type GridHeaderController,
} from "./grid-header-controller";
import type {
  GridHeaderInteractionActions,
  GridHeaderInteractionMouseEvent,
} from "./grid-header-interaction-adapter";
import type {
  GridHeaderSelectionDragIntent,
} from "./header-selection-drag";
import type {
  GridHeaderSelectionDragWindowMouseEvent,
} from "./grid-header-selection-drag-adapter";
import type { GridFrameFillPreview } from "./grid-frame-snapshot";
import type { GridSheetOverlayViewModel } from "./grid-sheet-overlay-view-model";
import type { TableResizePreview } from "./table-resize-overlay";
import type { GridCanvasSurface } from "./canvas";
import type { GridPageViewMode } from "./page-layout-view-model";
import {
  createGridViewportCanvasSurfaceController,
  type GridViewportCanvasModel,
  type GridViewportCanvasPixelRatioProvider,
  type GridViewportCanvasSurfaceController,
} from "./grid-viewport-canvas";
import {
  createGridRootInteractionController,
  createGridRootElementListeners,
  createGridRootGlobalListeners,
  createGridRootSurfaceElementController,
  type GridRootScrollController,
  type GridRootInteractionController,
  type GridRootInteractionSystem,
  GridRootSurfaceElementController,
} from "./grid-root-interaction-controller";
import {
  applyGridRootScrollCommand,
  createGridRootScrollInteractionController,
  type GridRootScrollInteractionController,
  type GridRootScrollbarPointerDownEvent,
  type GridRootScrollbarWindowPointerEvent,
  type GridRootWheelInteractionEvent,
} from "./grid-root-scroll-interaction-controller";
import type { GridRootScrollbarModel } from "./grid-root-scrollbar-model";
import type {
  GridCellPointResolver,
  GridSheetPointResolver,
  GridSurfaceInteractionResolver,
} from "./grid-surface-interaction-resolver";
import {
  createGridSurfaceBodyController,
  type GridSurfaceBodyContextMenuAction,
  type GridSurfaceBodyMouseEvent,
} from "./grid-surface-body-controller";
import {
  createGridSurfaceCellPointerController,
  type GridSurfaceCellPointerEvent,
  type GridSurfaceCellPointerWindowEvent,
} from "./grid-surface-cell-pointer-controller";
import {
  createGridSurfaceBodyOverlayController,
  type GridSurfaceBodyOverlayPointerEvent,
} from "./grid-surface-body-overlay-controller";
import {
  createGridSurfaceController,
} from "./grid-surface-controller";
import {
  createGridSurfaceTableSelectionController,
  type GridSurfaceTableSelectionMouseEvent,
  type GridSurfaceTableSelectionPointerEvent,
} from "./grid-surface-table-selection-controller";
import type {
  GridSurfaceBodyOverlayInteractionHandlers,
  GridSurfaceBodyInteractionHandlers,
  GridSurfaceTableSelectionInteractionHandlers,
} from "./grid-surface-interaction-adapter";
import {
  isGridSurfaceTableSelectionEvent,
} from "./grid-surface-interaction-intents";
import type { GridRootVirtualScrollController } from "./grid-root-virtual-scroll-controller";
import type { GridViewportSizeSnapshot } from "./grid-viewport-state";
import {
  createGridWindowRuntimeController,
  type GridWindowRuntimeController,
} from "./grid-window-runtime-controller";
import {
  createGridAutofillDragController,
  type GridAutofillDragKeyboardEvent,
  type GridAutofillDragPointerEvent,
} from "./grid-autofill-drag-controller";
import {
  createGridTableResizeDragController,
  type GridTableResizeDragKeyboardEvent,
  type GridTableResizeDragPointerEvent,
} from "./grid-table-resize-drag-controller";
import {
  createGridResizeDragController,
  type GridResizeDragKeyboardEvent,
  type GridResizeDragMouseEvent,
} from "./grid-resize-drag-controller";
import {
  createAutoExpandedRowKey,
  getGridResizeCursor,
  type GridResizeAxis,
  type GridResizePreview,
} from "./grid-resize-model";
import {
  createGridResizeDomMeasurementHost,
  getGridAutoFitSizeFromSession,
  recomputeAutoExpandedRowHeightsFromSession,
  type GridResizeMeasurementHost,
} from "./grid-resize-measurement";
import {
  createGridResizeOverlayViewModel,
  type GridResizeOverlayRootRect,
} from "./grid-resize-overlay-view-model";
import type {
  GridRootWindowDragController,
} from "./grid-root-interaction-system";
import type { GridWindowModel } from "./grid-window-model";
import type { GridFilterHeaderTarget } from "./filter-header-overlay-view-model";
import type { CanvasCellSourceReadModel } from "./sheet-canvas-cell-model";
import type {
  FreezePaneMetrics,
  GridRenderTransaction,
  GridRenderTransactionOptions,
  RenderSurfaceChrome,
  SheetPoint,
} from "./transaction";
import {
  getGridSplitPaneAtPoint,
  getGridSplitPaneAxisPeers,
  type GridSplitPaneId,
  type GridSplitPanePreference,
  type GridSplitPaneScrollPositions,
} from "./split-pane-view-model";

const DEFAULT_SCROLLBAR_OVERLAY_VISIBLE_MS = 900;
const DEFAULT_GRID_RUNTIME_SHEET_ID = "__grid_runtime_default_sheet__";
const EMPTY_SELECTION: SelectionState = {
  activeCell: {
    col: 0,
    row: 0,
  },
  ranges: [],
};
const EMPTY_GRID_LAYOUT: GridLayoutMetrics = {
  columnBoundaries: [0],
  height: 0,
  rowBoundaries: [0],
  width: 0,
};
const TABLE_RESIZE_DRAG_CURSOR = "nwse-resize";

export type {
  GridRuntimeEventListener,
  GridRuntimeEventListenerOptions,
  GridRuntimeEventTarget,
  GridRuntimeGlobalEventTargetName,
  GridRuntimeGlobalEventTargetProvider,
} from "./grid-runtime-event-target";
export type {
  GridRuntimeMountInput,
  GridRuntimeSnapshot,
  GridRuntimeStatus,
} from "./grid-runtime-host-state";
export type {
  GridRuntimeRepaintCallback,
  GridRuntimeRepaintCancel,
  GridRuntimeRepaintScheduler,
} from "./grid-runtime-repaint";
export type {
  GridRuntimeViewportFallbackSizeProvider,
} from "./grid-runtime-viewport";
export type GridRuntimeTimeoutCallback = () => void;
export type GridRuntimeTimeoutCancel = () => void;
export type GridRuntimeTimeoutScheduler = (
  callback: GridRuntimeTimeoutCallback,
  delayMs: number,
) => GridRuntimeTimeoutCancel;
export type GridRuntimeResizeMeasurementHostProvider =
  () => GridResizeMeasurementHost | null;
export type GridRuntimeRootInteractionEventPredicate = (
  event: unknown,
) => boolean;
export interface GridRuntimeKeyboardClipboardController<
  TKeyboardEvent = unknown,
  TClipboardEvent = unknown,
> {
  onCopy: (event: TClipboardEvent) => void;
  onCut: (event: TClipboardEvent) => void;
  onKeyDown: (event: TKeyboardEvent) => void;
  onPaste: (event: TClipboardEvent) => void;
}
export interface GridRuntimeActiveCellIntoViewInput {
  activeCell: CellCoord;
  scrollController?: GridRootScrollController | null;
  virtualScrollController?: GridRootVirtualScrollController | null;
}
export type GridRuntimeSheetOverlayModel = GridSheetOverlayViewModel<
  GridFilterHeaderTarget,
  unknown,
  unknown
>;
export type GridRuntimeRendererModel = GridRendererRuntimeModel;
export type GridRuntimeRendererModelListener = RuntimeRendererModelListener;
export type GridRuntimeSheetOverlayModelListener =
  RuntimeSheetOverlayModelListener;
export type GridRuntimeResizePreview = GridResizePreview;
export interface GridRuntimeContextMenuState<TContextMenuKind = unknown> {
  kind: TContextMenuKind;
  x: number;
  y: number;
}
export type GridRuntimeScrollInteractionController =
  GridRootScrollInteractionController;
export type GridRuntimeSurfaceInteractionModel =
  GridRendererRuntimeSurfaceInteractionModel;
export type GridRuntimeSurfaceInteractionModelInput = Pick<
  GridRendererRuntimeSurfaceInteractionInput,
  | "cols"
  | "rows"
>;
export type GridRuntimeBodyOverlayInteractionInput = Record<string, never>;
export type GridRuntimeBodyOverlayInteractionHandlers<TPointerEvent = unknown> =
  GridSurfaceBodyOverlayInteractionHandlers<TPointerEvent>;
export interface GridRuntimeBodyInteractionInput {
  closeContextMenu: () => void;
  focusEditor?: () => void;
  focusGrid?: () => void;
  openContextMenu: (action: GridSurfaceBodyContextMenuAction) => void;
}
export type GridRuntimeBodyInteractionHandlers<TMouseEvent = unknown> =
  GridSurfaceBodyInteractionHandlers<TMouseEvent>;
export interface GridRuntimeEditorSelectionRange {
  end: number;
  start: number;
}
export type GridRuntimeInteractionHostActions = Record<string, never>;
export interface GridRuntimeCellPointerInteractionInput<TEditorTarget> {
  closeContextMenu: () => void;
  focusGrid: () => void;
  getEditorRestoreTarget: () => TEditorTarget;
  restoreEditorFocus: (
    target: TEditorTarget,
    selectionRange: GridRuntimeEditorSelectionRange | null,
  ) => void;
}
export interface GridRuntimeCellPointerInteractionHandlers<
  TPointerEvent = unknown,
  TWindowPointerEvent = unknown,
> {
  onPointerDown: (event: TPointerEvent) => boolean;
  onWindowBlur: () => void;
  onWindowPointerCancel: (event: TWindowPointerEvent) => void;
  onWindowPointerMove: (event: TWindowPointerEvent) => void;
  onWindowPointerUp: (event: TWindowPointerEvent) => void;
}
export interface GridRuntimeHeaderInteractionInput
  extends Omit<
    GridHeaderInteractionActions,
    | "autofitColumn"
    | "autofitRow"
    | "resizeColumn"
    | "resizeRow"
    | "selectAll"
    | "selectColumn"
    | "selectRow"
    | "setCursor"
  > {
  focusGrid?: () => void;
}
export type GridRuntimeHeaderInteractionHandlers<
  TMouseEvent = unknown,
  TWindowMouseEvent = unknown,
> = GridHeaderController<
  TMouseEvent & GridHeaderInteractionMouseEvent,
  TWindowMouseEvent & GridHeaderSelectionDragWindowMouseEvent
>;
export interface GridRuntimeTableSelectionInteractionInput {
  focusGrid?: () => void;
}
export type GridRuntimeTableSelectionInteractionHandlers<
  TPointerEvent = unknown,
  TMouseEvent = unknown,
> = GridSurfaceTableSelectionInteractionHandlers<TPointerEvent> & {
  isTableSelectionEvent: (event: TMouseEvent) => boolean;
};
export type GridRuntimeRootInteractionSystem<
  TRootMouseEvent = unknown,
  TWindowMouseEvent = unknown,
  TKeyboardEvent = unknown,
  TCanvasPointerEvent = unknown,
  TCanvasMouseEvent = unknown,
  TWindowPointerEvent = unknown,
> = GridRootInteractionSystem<
  TRootMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TCanvasPointerEvent,
  TCanvasMouseEvent,
  TWindowPointerEvent
>;
export type GridRuntimeInteractionSystemInput<
  TRootMouseEvent = unknown,
  TWindowMouseEvent = unknown,
  TKeyboardEvent = unknown,
  TCanvasPointerEvent = unknown,
  TCanvasMouseEvent = unknown,
  TWindowPointerEvent = unknown,
> = GridRendererRuntimeRootInteractionInput<
  TRootMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TCanvasPointerEvent,
  TCanvasMouseEvent,
  TWindowPointerEvent
>;
export type GridRuntimeRootInteractionController<
  TRootMouseEvent = unknown,
  TWindowMouseEvent = unknown,
  TKeyboardEvent = unknown,
  TCanvasPointerEvent = unknown,
  TCanvasMouseEvent = unknown,
  TWindowPointerEvent = unknown,
> = GridRootInteractionController<
  TRootMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TCanvasPointerEvent,
  TCanvasMouseEvent,
  TWindowPointerEvent
>;
export type GridRuntimeSurfaceController<
  TPointerEvent = unknown,
  TMouseEvent = unknown,
  TWindowPointerEvent = unknown,
> = GridRootSurfaceElementController<
  TPointerEvent,
  TMouseEvent,
  TWindowPointerEvent
>;
export interface GridRuntimeHostStateInput<
  TCanvasPointerEvent = unknown,
  TCanvasMouseEvent = unknown,
  TWindowPointerEvent = unknown,
  TRootMouseEvent = unknown,
  TWindowMouseEvent = unknown,
  TKeyboardEvent = unknown,
  TClipboardEvent = unknown,
> {
  isEditingCell: boolean;
  keyboardClipboardController:
    | GridRuntimeKeyboardClipboardController<TKeyboardEvent, TClipboardEvent>
    | null;
  interactionSystem?:
    | GridRuntimeRootInteractionSystem<
      TRootMouseEvent,
      TWindowMouseEvent,
      TKeyboardEvent,
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent
    >
    | null;
  scrollController?: GridRootScrollController | null;
  virtualScrollController?: GridRootVirtualScrollController | null;
}

interface GridRuntimeRootControllerSyncInput<
  TCanvasPointerEvent = unknown,
  TCanvasMouseEvent = unknown,
  TWindowPointerEvent = unknown,
  TRootMouseEvent = unknown,
  TWindowMouseEvent = unknown,
  TKeyboardEvent = unknown,
> {
  interactionSystem:
    | GridRuntimeRootInteractionSystem<
      TRootMouseEvent,
      TWindowMouseEvent,
      TKeyboardEvent,
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent
    >
    | null;
  scrollController?: GridRootScrollController | null;
  virtualScrollController?: GridRootVirtualScrollController | null;
}

interface GridRuntimeRendererModelRefreshOptions {
  notifySheetOverlay?: boolean;
}

type GridRuntimeRendererSessionWithCells =
  GridRendererSessionWithCells<CanvasCellSourceReadModel, unknown>;

type GridRuntimeBoundSession = GridRuntimeSessionBinding<
  CanvasCellSourceReadModel,
  unknown,
  unknown,
  unknown
>;

export interface GridRuntimeWindowStateInput {
  activeSheetId?: string;
  chrome: RenderSurfaceChrome;
  cols: number;
  freeze?: Pick<
    FreezePaneMetrics,
    "frozenColumns" | "frozenRows" | "height" | "width"
  >;
  layout: GridLayoutMetrics;
  onViewportChange?: () => void;
  overscan?: LayoutOverscan;
  rows: number;
  splitPane?: GridRenderTransactionOptions["splitPane"];
  splitPaneSheetId?: string;
}

export interface GridRuntimeSessionBinding<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
  TContextMenuKind = unknown,
  TContextMenuModel = unknown,
> {
  contextMenu?: Omit<
    GridRendererRuntimeContextMenuInput<
      TContextMenuKind,
      TContextMenuModel
    >,
    "state"
  >;
  interaction: GridRendererInteractionSession;
  invalidation: GridRendererInvalidationSource;
  session: GridRendererSessionWithCells<TReadModel, TReadContext>;
}

export interface GridRuntimeSessionFrameInput {
  chrome?: RenderSurfaceChrome;
  cols?: number;
  layout?: GridLayoutMetrics;
  overscan?: LayoutOverscan;
  paintCacheKey?: unknown;
  pageViewMode?: GridPageViewMode;
  rows?: number;
  splitPane?: Partial<GridSplitPanePreference> | null;
  splitPaneSheetId?: string;
  zoom?: number;
}

export interface GridRuntimeWindowState {
  model: GridWindowModel;
  viewportControllerRevision: number;
}

interface GridRuntimeWindowControllerKey {
  activeSheetId: string;
  chrome: RenderSurfaceChrome;
  freeze?: Pick<
    FreezePaneMetrics,
    "frozenColumns" | "frozenRows" | "height" | "width"
  >;
  layout: GridLayoutMetrics;
}

interface GridRuntimeSplitPaneSheetState {
  model: NonNullable<GridRenderTransactionOptions["splitPane"]>;
  preferenceKey: string;
  scrolls: GridSplitPaneScrollPositions;
}

interface GridRuntimeSessionScrollTargetIntoViewSnapshot {
  activeSheetId: string;
  col: number;
  layout: GridLayoutMetrics;
  row: number;
}

type GridRuntimeRootElementEventType =
  | "contextmenu"
  | "dblclick"
  | "mousedown"
  | "mouseleave"
  | "mousemove";
type GridRuntimeKeyboardClipboardEventType =
  | "copy"
  | "cut"
  | "keydown"
  | "paste";
interface GridRuntimeKeyboardEventInput {
  altKey?: boolean;
  code?: string;
  ctrlKey?: boolean;
  key?: string;
  metaKey?: boolean;
  preventDefault?: () => void;
  shiftKey?: boolean;
}
interface GridRuntimeClipboardDataTransfer {
  getData: (type: string) => string;
  setData: (type: string, data: string) => void;
}
interface GridRuntimeClipboardEventInput {
  clipboardData?: GridRuntimeClipboardDataTransfer | null;
  preventDefault?: () => void;
}
type GridRuntimeCanvasEventType =
  | "contextmenu"
  | "dblclick"
  | "pointerdown"
  | "pointerleave"
  | "pointermove";
interface GridRuntimeCanvasEventTarget extends GridRuntimeEventTarget {
  style?: {
    cursor: string;
  };
}

type GridRuntimeRootElementEventTarget = GridRuntimeEventTarget;
interface GridRuntimeRootFocusTarget {
  focus: () => void;
}

interface GridRuntimeActiveElementHost {
  activeElement?: unknown;
  ownerDocument?: {
    activeElement?: unknown;
  } | null;
}

interface GridRuntimeTextInputTarget {
  focus?: () => void;
  isConnected?: boolean;
  matches?: (selector: string) => boolean;
  setSelectionRange?: (start: number, end: number) => void;
}

interface GridRuntimeAnimationFrameHost {
  requestAnimationFrame?: (callback: () => void) => unknown;
}
interface GridRuntimeRootCursorTarget {
  style?: {
    cursor: string;
    userSelect?: string;
  };
}
interface GridRuntimeResizeCursorTargetSnapshot {
  previousCursor: string;
  previousUserSelect: string | null;
  target: GridRuntimeRootCursorTarget;
}

export interface GridRuntimeOptions {
  createCanvasSurface?: () => GridCanvasSurface;
  getGlobalEventTarget?: GridRuntimeGlobalEventTargetProvider;
  getPixelRatio?: GridViewportCanvasPixelRatioProvider;
  getResizeMeasurementHost?: GridRuntimeResizeMeasurementHostProvider;
  getViewportFallbackSize?: GridRuntimeViewportFallbackSizeProvider;
  scheduleInteractionRefresh?: GridRuntimeRepaintScheduler;
  scheduleScrollbarOverlayHide?: GridRuntimeTimeoutScheduler;
  scheduleRepaint?: GridRuntimeRepaintScheduler;
  scrollbarOverlayVisibleMs?: number;
  shouldHandleRootInteractionEvent?: GridRuntimeRootInteractionEventPredicate;
}

export interface GridRuntime<
  TRootElement = unknown,
  TCanvasElement extends GridCanvasSurface = GridCanvasSurface,
  TOverlayHostElement = unknown,
  TCanvasPointerEvent = unknown,
  TCanvasMouseEvent = unknown,
  TWindowPointerEvent = unknown,
  TRootMouseEvent = unknown,
  TWindowMouseEvent = unknown,
  TKeyboardEvent = unknown,
  TClipboardEvent = unknown,
> {
  attachCanvasElement: (element: TCanvasElement | null) => void;
  attachOverlayCanvasElement: (element: TCanvasElement | null) => void;
  attachKeyboardClipboardController: (
    controller: GridRuntimeKeyboardClipboardController<
      TKeyboardEvent,
      TClipboardEvent
    > | null,
  ) => void;
  attachOverlayHostElement: (element: TOverlayHostElement | null) => void;
  attachRootInteractionController: (
    controller: GridRuntimeRootInteractionController<
      TRootMouseEvent,
      TWindowMouseEvent,
      TKeyboardEvent,
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent
    > | null,
  ) => void;
  attachRootElement: (element: TRootElement | null) => void;
  attachScrollInteractionController: (
    controller: GridRuntimeScrollInteractionController | null,
  ) => void;
  attachSurfaceController: (
    controller: GridRuntimeSurfaceController<
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent
    > | null,
  ) => void;
  dispose: () => void;
  closeContextMenu: () => boolean;
  getAutofillDragController: () => GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent,
    TWindowPointerEvent
  >;
  getHeaderResizeDragController: () => GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent,
    TWindowPointerEvent
  >;
  getTableResizeDragController: () => GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent,
    TWindowPointerEvent
  >;
  createBodyOverlayInteractionHandlers: (
    input?: GridRuntimeBodyOverlayInteractionInput,
  ) => GridRuntimeBodyOverlayInteractionHandlers<TCanvasPointerEvent>;
  createBodyInteractionHandlers: (
    input: GridRuntimeBodyInteractionInput,
  ) => GridRuntimeBodyInteractionHandlers<TCanvasMouseEvent>;
  createCellPointerInteractionHandlers: <
    TEditorTarget,
  >(
    input: GridRuntimeCellPointerInteractionInput<TEditorTarget>,
  ) => GridRuntimeCellPointerInteractionHandlers<
    TCanvasPointerEvent,
    TWindowPointerEvent
  >;
  createHeaderInteractionHandlers: (
    input: GridRuntimeHeaderInteractionInput,
  ) => GridRuntimeHeaderInteractionHandlers<
    TRootMouseEvent,
    TWindowMouseEvent
  >;
  createTableSelectionInteractionHandlers: (
    input?: GridRuntimeTableSelectionInteractionInput,
  ) => GridRuntimeTableSelectionInteractionHandlers<
    TCanvasPointerEvent,
    TCanvasMouseEvent
  >;
  createSurfaceInteractionModel: (
    input: GridRuntimeSurfaceInteractionModelInput,
  ) => GridRuntimeSurfaceInteractionModel;
  getCellFromPoint: GridCellPointResolver;
  getRendererModel: () => GridRendererRuntimeModel | null;
  getResizePreview: () => GridRuntimeResizePreview | null;
  getSheetPointFromPoint: GridSheetPointResolver;
  getSheetOverlayModel: () => GridRuntimeSheetOverlayModel | null;
  getSnapshot: () => GridRuntimeSnapshot<
    TRootElement,
    TCanvasElement,
    TOverlayHostElement
  >;
  getFillPreview: () => GridFrameFillPreview | null;
  getTableResizePreview: () => TableResizePreview | null;
  getViewportFallbackSize: () => GridViewportSizeSnapshot;
  isScrollbarOverlayVisible: () => boolean;
  measureViewportSize: () => GridViewportSizeSnapshot | null;
  refreshViewportSize: () => boolean;
  mount: (
    input?: GridRuntimeMountInput<
      TRootElement,
      TCanvasElement,
      TOverlayHostElement
    >,
  ) => void;
  repaint: () => boolean;
  openContextMenu: (state: GridRuntimeContextMenuState) => boolean;
  setFillPreview: (preview: GridFrameFillPreview | null) => boolean;
  setTableResizePreview: (preview: TableResizePreview | null) => boolean;
  showScrollbarOverlay: () => boolean;
  syncInteractionSystem: (
    input: GridRuntimeInteractionSystemInput<
      TRootMouseEvent,
      TWindowMouseEvent,
      TKeyboardEvent,
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent
    > | null,
  ) => GridRendererRuntimeRootInteractionModel<
    TRootMouseEvent,
    TWindowMouseEvent,
    TKeyboardEvent,
    TCanvasPointerEvent,
    TCanvasMouseEvent,
    TWindowPointerEvent
  > | null;
  syncInteractionHostActions: (
    input?: GridRuntimeInteractionHostActions | null,
  ) => GridRendererRuntimeRootInteractionModel<
    TRootMouseEvent,
    TWindowMouseEvent,
    TKeyboardEvent,
    TCanvasPointerEvent,
    TCanvasMouseEvent,
    TWindowPointerEvent
  > | null;
  subscribeRendererModel: (
    listener: GridRuntimeRendererModelListener,
  ) => () => void;
  subscribeSheetOverlayModel: (
    listener: GridRuntimeSheetOverlayModelListener,
  ) => () => void;
  syncActiveCellIntoView: (
    input: GridRuntimeActiveCellIntoViewInput,
  ) => boolean;
  syncHostState: (
    input: GridRuntimeHostStateInput<
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent,
      TRootMouseEvent,
      TWindowMouseEvent,
      TKeyboardEvent,
      TClipboardEvent
    >,
  ) => void;
  syncWindowState: (
    input: GridRuntimeWindowStateInput,
  ) => GridRuntimeWindowState;
  bindSessionRuntime: <
    TReadModel extends CanvasCellSourceReadModel,
    TReadContext,
    TContextMenuKind = unknown,
    TContextMenuModel = unknown,
  >(
    input: GridRuntimeSessionBinding<
      TReadModel,
      TReadContext,
      TContextMenuKind,
      TContextMenuModel
    >,
  ) => void;
  update: <
    TReadModel extends CanvasCellSourceReadModel,
    TReadContext,
    TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
    TSort = unknown,
    TFilterMenu = unknown,
    TContextMenuKind = unknown,
    TContextMenuModel = unknown,
  >(
    input: GridRendererRuntimeInput<
      TReadModel,
      TReadContext,
      TFilterTarget,
      TSort,
      TFilterMenu,
      TContextMenuKind,
      TContextMenuModel
    >,
  ) => GridRendererRuntimeModel<
    TFilterTarget,
    TSort,
    TFilterMenu,
    TContextMenuKind,
    TContextMenuModel
  >;
  updateSessionFrame: <
    TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
    TSort = unknown,
    TFilterMenu = unknown,
    TContextMenuKind = unknown,
    TContextMenuModel = unknown,
  >(
    input?: GridRuntimeSessionFrameInput,
  ) => GridRendererRuntimeModel<
    TFilterTarget,
    TSort,
    TFilterMenu,
    TContextMenuKind,
    TContextMenuModel
  >;
}

export function createGridRuntime<
  TRootElement = unknown,
  TCanvasElement extends GridCanvasSurface = GridCanvasSurface,
  TOverlayHostElement = unknown,
  TCanvasPointerEvent = unknown,
  TCanvasMouseEvent = unknown,
  TWindowPointerEvent = unknown,
  TRootMouseEvent = unknown,
  TWindowMouseEvent = unknown,
  TKeyboardEvent = unknown,
  TClipboardEvent = unknown,
>({
  createCanvasSurface,
  getGlobalEventTarget,
  getPixelRatio,
  getResizeMeasurementHost,
  getViewportFallbackSize: getViewportFallbackSizeOption,
  scheduleInteractionRefresh,
  scheduleScrollbarOverlayHide,
  scheduleRepaint,
  scrollbarOverlayVisibleMs = DEFAULT_SCROLLBAR_OVERLAY_VISIBLE_MS,
  shouldHandleRootInteractionEvent,
}: GridRuntimeOptions = {}): GridRuntime<
  TRootElement,
  TCanvasElement,
  TOverlayHostElement,
  TCanvasPointerEvent,
  TCanvasMouseEvent,
  TWindowPointerEvent,
  TRootMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TClipboardEvent
> {
  const runtimeHostState = createGridRuntimeHostState<
    TRootElement,
    TCanvasElement,
    TOverlayHostElement
  >();
  let status: GridRuntimeStatus = "idle";
  const runtimeViewportController = createGridRuntimeViewportController({
    getGlobalEventTarget,
    getRootElement: runtimeHostState.getRootElement,
    getViewportFallbackSize: getViewportFallbackSizeOption,
    isDisposed: () => status === "disposed",
  });
  const getViewportFallbackSize =
    runtimeViewportController.getViewportFallbackSize;
  const measureViewportSize = runtimeViewportController.measureViewportSize;
  const runWithRuntimeViewportChangeListenerSuppressed =
    runtimeViewportController.runWithChangeListenerSuppressed;
  let canvasSurfaceController: GridViewportCanvasSurfaceController | null = null;
  let overlayCanvasElement: TCanvasElement | null = null;
  let detachCanvasSurfaceListeners: (() => void) | null = null;
  let detachRootInteractionListeners: (() => void) | null = null;
  let detachRootKeyboardClipboardListeners: (() => void) | null = null;
  let detachRootScrollInteractionListeners: (() => void) | null = null;
  let fillPreview: GridFrameFillPreview | null = null;
  let keyboardClipboardController:
    | GridRuntimeKeyboardClipboardController<TKeyboardEvent, TClipboardEvent>
    | null = null;
  let lastRootFocusEditingCell: boolean | null = null;
  let rendererModel: GridRendererRuntimeModel | null = null;
  const runtimeRepaintController = createGridRuntimeRepaintController({
    canRepaint: () => Boolean(canvasSurfaceController && rendererModel),
    repaint: () => {
      if (!canvasSurfaceController || !rendererModel) return false;

      const model = rendererModel.viewportCanvasModel;
      canvasSurfaceController.paint({
        model: createScrollbarOverlayPaintModel(model),
        paintCacheKey: model.paintCacheKey,
      });
      return true;
    },
    scheduleRepaint,
  });
  let rendererInteraction: GridRendererInteractionSession | null = null;
  let rendererSession: GridRuntimeRendererSessionWithCells | null = null;
  let runtimeSessionBinding: GridRuntimeBoundSession | null = null;
  let lastSessionActiveCellIntoView:
    GridRuntimeSessionScrollTargetIntoViewSnapshot | null = null;
  let lastSessionSelectionFocusIntoView:
    GridRuntimeSessionScrollTargetIntoViewSnapshot | null = null;
  let runtimeSessionLayoutCache: GridRuntimeSessionFrameLayoutCache | null =
    null;
  let runtimeSessionInvalidationSource: GridRendererInvalidationSource | null = null;
  let detachRuntimeSessionInvalidation: (() => void) | null = null;
  let cancelScheduledRuntimeSessionRefresh: GridRuntimeRepaintCancel | null = null;
  let deferRuntimeSessionRefreshToInteractionFrame = false;
  let scrollSelectionFocusIntoViewOnNextRefresh = false;
  let runtimeSheetOverlayModel: GridRuntimeSheetOverlayModel | null = null;
  let runtimeGridSize: GridRuntimeGridSize = {
    cols: 0,
    rows: 0,
  };
  let runtimeBodyOverlayCursor: string | null = null;
  let runtimeHeaderCursor: string | null = null;
  let runtimeTableSelectionCursor: string | null = null;
  let refreshRendererModel: ((
    options?: GridRuntimeRendererModelRefreshOptions,
  ) => GridRendererRuntimeModel) | null = null;
  let contextMenuState: GridRuntimeContextMenuState | null = null;
  const runtimePublication = createGridRuntimePublication();
  let runtimeRootInteractionSystem: GridRuntimeRootInteractionSystem<
    TRootMouseEvent,
    TWindowMouseEvent,
    TKeyboardEvent,
    TCanvasPointerEvent,
    TCanvasMouseEvent,
    TWindowPointerEvent
  > | null = null;
  const runtimeRootInteractionController =
    createGridRootInteractionController<
      TRootMouseEvent,
      TWindowMouseEvent,
      TKeyboardEvent,
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent
    >({
      getInteractionSystem: () => runtimeRootInteractionSystem,
    });
  let runtimeScrollController: GridRootScrollController | null = null;
  let runtimeScrollInteractionController:
    | GridRuntimeScrollInteractionController
    | null = null;
  let runtimeScrollbarModel: GridRootScrollbarModel | null = null;
  let runtimeSurfaceController: GridRuntimeSurfaceController<
    TCanvasPointerEvent,
    TCanvasMouseEvent,
    TWindowPointerEvent
  > | null = null;
  let runtimeSurfaceCursor: string | null | undefined;
  let runtimeVirtualScrollController:
    | GridRootVirtualScrollController
    | null = null;
  let runtimeWindowController: GridWindowRuntimeController | null = null;
  let runtimeWindowControllerKey:
    | GridRuntimeWindowControllerKey
    | null = null;
  let runtimeWindowControllerRevision = 0;
  const runtimeSplitPaneStates = new Map<string, GridRuntimeSplitPaneSheetState>();
  let runtimeSplitPaneSheetId: string | null = null;
  let runtimeSplitPaneSheetState = createRuntimeSplitPaneSheetState();
  const refreshViewportSize = (): boolean => {
    const windowController = runtimeWindowController;
    if (!windowController) return false;

    const previousViewport = runtimeViewportController.getViewportState();
    runtimeViewportController.applyMeasuredViewportSize(
      windowController.rootViewportController,
    );
    const nextViewport = runtimeViewportController.getViewportState();
    return previousViewport.width !== nextViewport.width
      || previousViewport.height !== nextViewport.height
      || previousViewport.scrollLeft !== nextViewport.scrollLeft
      || previousViewport.scrollTop !== nextViewport.scrollTop;
  };
  let rootInteractionController: GridRuntimeRootInteractionController<
    TRootMouseEvent,
    TWindowMouseEvent,
    TKeyboardEvent,
    TCanvasPointerEvent,
    TCanvasMouseEvent,
    TWindowPointerEvent
  > | null = null;
  let scheduledScrollbarOverlayHideCancel:
    | GridRuntimeTimeoutCancel
    | null = null;
  let scrollInteractionController:
    | GridRuntimeScrollInteractionController
    | null = null;
  let scrollbarOverlayVisible = false;
  const autoExpandedRowBaseHeights = new Map<string, number>();
  let scheduledAutoExpandedRowHeightsCancel:
    | GridRuntimeRepaintCancel
    | null = null;
  let autoExpandedRowHeightsRecomputeDirty = false;
  let autoExpandedRowHeightsRecomputeRunning = false;
  let autoExpandedRowHeightsRecomputeWasEditing = false;
  let lastAutoExpandedRowHeightsRevisionKey: string | null = null;
  let headerResizeDragCursorTargets:
    GridRuntimeResizeCursorTargetSnapshot[] = [];
  let resizePreview: GridResizePreview | null = null;
  let tableResizeDragCursorTarget: GridRuntimeRootCursorTarget | null = null;
  let tableResizeDragPreviousCursor: string | null = null;
  let tableResizePreview: TableResizePreview | null = null;
  let surfaceController: GridRuntimeSurfaceController<
    TCanvasPointerEvent,
    TCanvasMouseEvent,
    TWindowPointerEvent
  > | null = null;
  const cancelScheduledRepaint =
    runtimeRepaintController.cancelScheduledRepaint;
  const flushScheduledRepaint =
    runtimeRepaintController.flushScheduledRepaint;
  const repaint = runtimeRepaintController.repaint;
  const requestRepaint = runtimeRepaintController.requestRepaint;

  const attachRootElement = (element: TRootElement | null) => {
    if (status === "disposed") return;
    if (runtimeHostState.getRootElement() !== element) {
      lastRootFocusEditingCell = null;
    }
    detachRootInteractionListeners?.();
    detachRootInteractionListeners = null;
    detachRootKeyboardClipboardListeners?.();
    detachRootKeyboardClipboardListeners = null;
    detachRootScrollInteractionListeners?.();
    detachRootScrollInteractionListeners = null;
    clearRootHeaderCursor();
    runtimeHostState.attachRootElement(element);
    syncRootHeaderCursor();
    if (resizePreview) {
      syncRuntimeSheetOverlayModel();
      runtimePublication.requestSheetOverlayModelNotification();
    }
    bindRootInteractionListeners();
    bindRootKeyboardClipboardListeners();
    bindRootScrollInteractionListeners();
    syncRuntimeViewportSizeController({ force: true });
    syncRuntimeSessionHostState();
  };
  const attachCanvasElement = (element: TCanvasElement | null) => {
    if (status === "disposed") return;
    detachCanvasSurfaceListeners?.();
    detachCanvasSurfaceListeners = null;
    clearCanvasSurfaceCursor();
    runtimeHostState.attachCanvasElement(element);
    syncCanvasSurfaceController();
    bindCanvasSurfaceListeners();
    requestRepaint();
  };
  const attachOverlayCanvasElement = (element: TCanvasElement | null) => {
    if (status === "disposed") return;
    overlayCanvasElement = element;
    syncCanvasSurfaceController();
    requestRepaint();
  };
  const syncCanvasSurfaceController = () => {
    const element = runtimeHostState.getCanvasElement();
    canvasSurfaceController = element
      ? createGridViewportCanvasSurfaceController({
          canvas: element,
          createCacheCanvas: createCanvasSurface,
          getPixelRatio,
          ...(overlayCanvasElement ? { overlayCanvas: overlayCanvasElement } : {}),
        })
      : null;
  };
  const attachOverlayHostElement = (element: TOverlayHostElement | null) => {
    if (status === "disposed") return;
    runtimeHostState.attachOverlayHostElement(element);
  };
  const attachKeyboardClipboardController = (
    controller: GridRuntimeKeyboardClipboardController<
      TKeyboardEvent,
      TClipboardEvent
    > | null,
  ) => {
    if (status === "disposed" || keyboardClipboardController === controller) {
      return;
    }
    keyboardClipboardController = controller;
    bindRootKeyboardClipboardListeners();
  };
  const attachRootInteractionController = (
    controller: GridRuntimeRootInteractionController<
      TRootMouseEvent,
      TWindowMouseEvent,
      TKeyboardEvent,
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent
    > | null,
  ) => {
    if (status === "disposed" || rootInteractionController === controller) {
      return;
    }
    rootInteractionController = controller;
    bindRootInteractionListeners();
  };
  const attachScrollInteractionController = (
    controller: GridRuntimeScrollInteractionController | null,
  ) => {
    if (status === "disposed" || scrollInteractionController === controller) {
      return;
    }
    scrollInteractionController = controller;
    bindRootScrollInteractionListeners();
  };
  const attachSurfaceController = (
    controller: GridRuntimeSurfaceController<
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent
    > | null,
  ) => {
    if (status === "disposed" || surfaceController === controller) {
      return;
    }
    surfaceController = controller;
    bindCanvasSurfaceListeners();
  };
  const getRuntimeViewportState = runtimeViewportController.getViewportState;
  const updateRuntimeViewportState =
    runtimeViewportController.updateViewportState;
  const syncRootFocus = ({ isEditingCell }: { isEditingCell: boolean }) => {
    if (status === "disposed") return;
    if (lastRootFocusEditingCell === null) {
      lastRootFocusEditingCell = isEditingCell;
      return;
    }

    const shouldSyncFocus = lastRootFocusEditingCell !== isEditingCell;
    lastRootFocusEditingCell = isEditingCell;
    if (!shouldSyncFocus || isEditingCell) return;
    const rootElement = runtimeHostState.getRootElement();
    if (hasRuntimeActiveTextInput(rootElement)) return;
    getRootFocusTarget(rootElement)?.focus();
  };
  const syncHostState = (
    input: GridRuntimeHostStateInput<
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent,
      TRootMouseEvent,
      TWindowMouseEvent,
      TKeyboardEvent,
      TClipboardEvent
    >,
  ) => {
    if (status === "disposed") return;
    attachKeyboardClipboardController(input.keyboardClipboardController);
    if ("interactionSystem" in input) {
      syncRuntimeRootControllers({
        interactionSystem: input.interactionSystem ?? null,
        scrollController: input.scrollController,
        virtualScrollController: input.virtualScrollController,
      });
    }
    syncRootFocus({
      isEditingCell: input.isEditingCell,
    });
  };
  const getCellFromPoint: GridCellPointResolver = (
    clientX,
    clientY,
    clampToGrid,
  ) => {
    if (activateRuntimeSplitPaneAtClientPoint(clientX, clientY)) {
      refreshRuntimeRendererModelFromSession();
    }
    return rendererModel?.surfaceResolverModel.getCellFromPoint(
      clientX,
      clientY,
      clampToGrid,
    ) ?? null;
  };
  const getSheetPointFromPoint: GridSheetPointResolver = (
    clientX,
    clientY,
  ): SheetPoint | null =>
    rendererModel?.surfaceResolverModel.getSheetPointFromPoint(
      clientX,
      clientY,
    ) ?? null;
  const createSurfaceInteractionModel = (
    input: GridRuntimeSurfaceInteractionModelInput,
  ) => {
    return createGridRendererRuntimeSurfaceInteractionModel({
      cols: input.cols,
      getCellFromPoint,
      interactionResolver: rendererModel?.surfaceResolverModel.interactionResolver
        ?? createEmptySurfaceInteractionResolver(),
      rows: input.rows,
      selection: rendererModel?.interactionFrameModel.fillModel.selection
        ?? EMPTY_SELECTION,
      startFillDrag: runtimeAutofillDragController.startFillDrag,
      startTableResizeDrag: runtimeTableResizeDragController.startTableResizeDrag,
    });
  };
  const createBodyOverlayInteractionHandlers = (
    _input: GridRuntimeBodyOverlayInteractionInput = {},
  ):
    GridRuntimeBodyOverlayInteractionHandlers<TCanvasPointerEvent> => {
    const controller =
      createGridSurfaceBodyOverlayController<GridSurfaceBodyOverlayPointerEvent>({
        actions: {
          setCursor: setRuntimeBodyOverlayCursor,
          startFillDrag: runtimeAutofillDragController.startFillDrag,
          startTableResizeDrag: runtimeTableResizeDragController.startTableResizeDrag,
        },
        getInteractionResolver: () =>
          rendererModel?.surfaceResolverModel.interactionResolver
          ?? createEmptySurfaceInteractionResolver(),
      });

    return {
      cursor: null,
      onPointerDown: (event) => controller.onPointerDown(
        event as unknown as GridSurfaceBodyOverlayPointerEvent,
      ),
      onPointerLeave: () => controller.onPointerLeave(),
      onPointerMove: (event) => controller.onPointerMove(
        event as unknown as GridSurfaceBodyOverlayPointerEvent,
      ),
    };
  };
  const createBodyInteractionHandlers = ({
    closeContextMenu,
    focusEditor,
    focusGrid,
    openContextMenu,
  }: GridRuntimeBodyInteractionInput):
    GridRuntimeBodyInteractionHandlers<TCanvasMouseEvent> => {
    const createController = () =>
      createGridSurfaceBodyController<GridSurfaceBodyMouseEvent>({
        actions: {
          closeContextMenu,
          doubleClickCell: (coord) => {
            if (!rendererSession) return;

            const started = rendererSession.editor.doubleClickCell(coord);
            if (!started) return;
            syncRuntimeEditorFocus(focusEditor);
            refreshRendererModel?.({ notifySheetOverlay: false });
          },
          focusGrid: () => syncRuntimeGridFocus(focusGrid),
          openContextMenu,
          prepareContextMenu: (target) => {
            const prepared =
              rendererSession?.selection.prepareBodyContextMenuSelection(
                target.coord,
                target.selected,
              )
              ?? false;
            if (!prepared) return false;

            refreshRendererModel?.({ notifySheetOverlay: false });
            return true;
          },
          shouldSuppressDoubleClick: isRuntimeTableSelectionEvent,
        },
        cols: runtimeGridSize.cols,
        getCellFromPoint,
        rows: runtimeGridSize.rows,
        selection: getRuntimeSelection(),
      });

    return {
      onContextMenu: (event) => createController().onContextMenu(
        event as unknown as GridSurfaceBodyMouseEvent,
      ),
      onDoubleClick: (event) => createController().onDoubleClick(
        event as unknown as GridSurfaceBodyMouseEvent,
      ),
    };
  };
  const createCellPointerInteractionHandlers = <
    TEditorTarget,
  >(
    input: GridRuntimeCellPointerInteractionInput<TEditorTarget>,
  ): GridRuntimeCellPointerInteractionHandlers<
    TCanvasPointerEvent,
    TWindowPointerEvent
  > => {
    const controller =
      createGridSurfaceCellPointerController<
        GridSurfaceCellPointerEvent,
        GridSurfaceCellPointerWindowEvent,
        TEditorTarget,
        GridRuntimeEditorSelectionRange
      >({
        getActions: () => ({
          ...input,
          beginPointerDrag: (coord, shift, additive) =>
            withRuntimeSessionRefreshDeferredToInteractionFrame(() => {
              const sessionState = rendererSession?.getState();
              const shouldRestoreEditorFocus =
                rendererSession?.editor.isFormulaMode() ?? false;
              const editorSelectionRange =
                shouldRestoreEditorFocus && sessionState
                  ? {
                      end: sessionState.editorSelectionEnd,
                      start: sessionState.editorSelectionStart,
                    }
                  : null;

              const accepted = rendererInteraction?.pointerDownOnCell(
                coord,
                shift,
                additive,
              ) ?? false;
              requestRuntimeRendererModelRefreshFromSession();

              return {
                editorSelectionRange,
                shouldRestoreEditorFocus,
                shouldFocusGrid: accepted,
              };
            }),
          pointerMoveToCell: (coord) =>
            withRuntimeSessionRefreshDeferredToInteractionFrame(() => {
              rendererInteraction?.pointerMoveToCell(coord);
              requestRuntimeRendererModelRefreshFromSession();
            }),
          pointerUp: () =>
            withRuntimeSessionRefreshDeferredToInteractionFrame(() => {
              rendererInteraction?.pointerUp();
              requestRuntimeRendererModelRefreshFromSession();
            }),
        }),
        getCellFromPoint: () => getCellFromPoint,
      });

    return {
      onPointerDown: (event) => controller.onPointerDown(
        event as unknown as GridSurfaceCellPointerEvent,
      ),
      onWindowBlur: () => controller.onWindowBlur(),
      onWindowPointerCancel: (event) => controller.onWindowPointerCancel(
        event as unknown as GridSurfaceCellPointerWindowEvent,
      ),
      onWindowPointerMove: (event) => controller.onWindowPointerMove(
        event as unknown as GridSurfaceCellPointerWindowEvent,
      ),
      onWindowPointerUp: (event) => controller.onWindowPointerUp(
        event as unknown as GridSurfaceCellPointerWindowEvent,
      ),
    };
  };
  const createHeaderInteractionHandlers = ({
    focusGrid,
    openColumnContextMenu,
    openRowContextMenu,
  }: GridRuntimeHeaderInteractionInput):
    GridRuntimeHeaderInteractionHandlers<TRootMouseEvent, TWindowMouseEvent> => {
    const controller = createGridHeaderController<
      GridHeaderInteractionMouseEvent,
      GridHeaderSelectionDragWindowMouseEvent
    >({
      getActions: () => ({
        autofitColumn: (action) => {
          runtimeHeaderResizeDragController.finishResizeDrag(false);
          autofitRuntimeHeaderResize("column", action.col);
        },
        autofitRow: (action) => {
          runtimeHeaderResizeDragController.finishResizeDrag(false);
          autofitRuntimeHeaderResize("row", action.row);
        },
        openColumnContextMenu: (action) => {
          const prepared =
            rendererSession?.selection.prepareColumnHeaderContextMenuSelection(
              action.col,
              runtimeGridSize.rows,
            )
            ?? false;
          if (!prepared) return;

          syncRuntimeGridFocus(focusGrid);
          refreshRendererModel?.({ notifySheetOverlay: false });
          openColumnContextMenu(action);
        },
        openRowContextMenu: (action) => {
          const prepared =
            rendererSession?.selection.prepareRowHeaderContextMenuSelection(
              action.row,
              runtimeGridSize.cols,
            )
            ?? false;
          if (!prepared) return;

          syncRuntimeGridFocus(focusGrid);
          refreshRendererModel?.({ notifySheetOverlay: false });
          openRowContextMenu(action);
        },
        resizeColumn: ({ col, startClientX, startWidth }) => {
          beginRuntimeHeaderResizeDragCursor("column");
          runtimeHeaderResizeDragController.startResizeDrag(
            "column",
            col,
            startClientX,
            startWidth,
          );
        },
        resizeRow: ({ row, startClientY, startHeight }) => {
          beginRuntimeHeaderResizeDragCursor("row");
          runtimeHeaderResizeDragController.startResizeDrag(
            "row",
            row,
            startClientY,
            startHeight,
          );
        },
        selectAll: () =>
          applyRuntimeHeaderSelectionResult(
            rendererSession?.selection.selectAllHeaders(
              runtimeGridSize.rows,
              runtimeGridSize.cols,
            )
            ?? false,
            focusGrid,
          ),
        selectColumn: ({ additive, col, shift }) =>
          applyRuntimeHeaderSelectionResult(
            rendererSession?.selection.selectColumnHeader(
              col,
              runtimeGridSize.rows,
              shift,
              additive,
            )
            ?? false,
            focusGrid,
          ),
        selectRow: ({ additive, row, shift }) =>
          applyRuntimeHeaderSelectionResult(
            rendererSession?.selection.selectRowHeader(
              row,
              runtimeGridSize.cols,
              shift,
              additive,
            )
            ?? false,
            focusGrid,
          ),
        setCursor: setRuntimeHeaderCursor,
      }),
      getInteractionResolver: getRuntimeInteractionResolver,
      onSelectionDragIntent: (intent) => {
        applyRuntimeHeaderDragIntent({
          focusGrid,
          intent,
        });
      },
    });

    return controller as unknown as GridRuntimeHeaderInteractionHandlers<
      TRootMouseEvent,
      TWindowMouseEvent
    >;
  };
  const createTableSelectionInteractionHandlers = ({
    focusGrid,
  }: GridRuntimeTableSelectionInteractionInput = {}):
    GridRuntimeTableSelectionInteractionHandlers<
      TCanvasPointerEvent,
      TCanvasMouseEvent
    > => {
    const controller =
      createGridSurfaceTableSelectionController<
        GridSurfaceTableSelectionPointerEvent,
        GridSurfaceTableSelectionMouseEvent
      >({
        actions: {
          selectTableRange: (intent, additive) => {
            const selected =
              rendererSession?.selection.selectTableRange(intent.hit.bounds, additive)
              ?? false;
            if (!selected) return;

            syncRuntimeGridFocus(focusGrid);
            refreshRendererModel?.({ notifySheetOverlay: false });
          },
          setCursor: setRuntimeTableSelectionCursor,
        },
        getFormulaMode: () => rendererSession?.editor.isFormulaMode() ?? false,
        getInteractionResolver: () =>
          getRuntimeInteractionResolver(),
        getSelection: getRuntimeSelection,
      });

    return {
      cursor: null,
      isTableSelectionEvent: (event) =>
        controller.isTableSelectionEvent(
          event as unknown as GridSurfaceTableSelectionMouseEvent,
        ),
      onPointerDown: (event) => controller.onPointerDown(
        event as unknown as GridSurfaceTableSelectionPointerEvent,
      ),
      onPointerLeave: () => controller.onPointerLeave(),
      onPointerMove: (event) => controller.onPointerMove(
        event as unknown as GridSurfaceTableSelectionPointerEvent,
      ),
    };
  };
  const syncInteractionSystem = (
    input: GridRuntimeInteractionSystemInput<
      TRootMouseEvent,
      TWindowMouseEvent,
      TKeyboardEvent,
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent
    > | null,
  ): GridRendererRuntimeRootInteractionModel<
    TRootMouseEvent,
    TWindowMouseEvent,
    TKeyboardEvent,
    TCanvasPointerEvent,
    TCanvasMouseEvent,
    TWindowPointerEvent
  > | null => {
    if (status === "disposed") return null;

    const rootInteractionModel = input
      ? createGridRendererRuntimeRootInteractionModel(input)
      : null;
    syncRuntimeRootControllers({
      interactionSystem: rootInteractionModel?.rootInteractionSystem ?? null,
    });

    return rootInteractionModel;
  };
  const createRuntimeInteractionSystemInput = ():
    GridRuntimeInteractionSystemInput<
    TRootMouseEvent,
    TWindowMouseEvent,
    TKeyboardEvent,
    TCanvasPointerEvent,
    TCanvasMouseEvent,
    TWindowPointerEvent
  > => {
    type RuntimeRootInteractionInput = GridRuntimeInteractionSystemInput<
      TRootMouseEvent,
      TWindowMouseEvent,
      TKeyboardEvent,
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent
    >;
    type RuntimeWindowDragController = GridRootWindowDragController<
      TWindowMouseEvent,
      TKeyboardEvent,
      TWindowPointerEvent
    >;
    const bodyOverlay = createBodyOverlayInteractionHandlers();
    const body = createBodyInteractionHandlers({
      closeContextMenu,
      openContextMenu: (action) => {
        openContextMenu(action);
      },
    });
    const cellPointer =
      createCellPointerInteractionHandlers<GridRuntimeTextInputTarget | null>({
        closeContextMenu,
        focusGrid: () => syncRuntimeGridFocus(),
        getEditorRestoreTarget: getRuntimeEditorRestoreTarget,
        restoreEditorFocus: restoreRuntimeEditorFocus,
      });
    const header = createHeaderInteractionHandlers({
      openColumnContextMenu: ({ clientX, clientY }) => {
        openContextMenu({
          kind: "column",
          x: clientX,
          y: clientY,
        });
      },
      openRowContextMenu: ({ clientX, clientY }) => {
        openContextMenu({
          kind: "row",
          x: clientX,
          y: clientY,
        });
      },
    });
    const tableSelection = createTableSelectionInteractionHandlers();

    return {
      autofillDragController:
        runtimeAutofillDragController as unknown as RuntimeWindowDragController,
      interactionControllers: {
        header: header as unknown as
          RuntimeRootInteractionInput["interactionControllers"]["header"],
        surface: createGridSurfaceController({
          body,
          bodyOverlay,
          cell: cellPointer,
          tableSelection,
        }),
      },
      resizeDragController:
        runtimeHeaderResizeDragController as unknown as
          RuntimeWindowDragController,
      tableResizeDragController:
        runtimeTableResizeDragController as unknown as
          RuntimeWindowDragController,
    };
  };
  const syncInteractionHostActions = (
    input: GridRuntimeInteractionHostActions | null = {},
  ): GridRendererRuntimeRootInteractionModel<
    TRootMouseEvent,
    TWindowMouseEvent,
    TKeyboardEvent,
    TCanvasPointerEvent,
    TCanvasMouseEvent,
    TWindowPointerEvent
  > | null => {
    return syncInteractionSystem(
      input === null ? null : createRuntimeInteractionSystemInput(),
    );
  };
  const syncRuntimeDefaultInteractionSystem = ():
    GridRendererRuntimeRootInteractionModel<
      TRootMouseEvent,
      TWindowMouseEvent,
      TKeyboardEvent,
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent
    > | null => {
    if (!rendererSession) return null;
    if (runtimeRootInteractionSystem) {
      syncRuntimeRootControllers({
        interactionSystem: runtimeRootInteractionSystem,
      });
      return null;
    }

    return syncInteractionSystem(createRuntimeInteractionSystemInput());
  };
  const isScrollbarOverlayVisible = () => scrollbarOverlayVisible;
  const showScrollbarOverlay = () => {
    if (status === "disposed") return false;

    cancelScheduledScrollbarOverlayHide();
    const wasVisible = scrollbarOverlayVisible;
    scrollbarOverlayVisible = true;
    scheduleScrollbarOverlayHideTimer();
    if (!wasVisible) {
      requestRepaint();
    }

    return !wasVisible;
  };
  const syncActiveCellIntoView = ({
    activeCell,
    scrollController,
    virtualScrollController,
  }: GridRuntimeActiveCellIntoViewInput) => {
    if (status === "disposed" || !rendererModel) return false;

    const activeScrollController =
      scrollController ?? runtimeWindowController?.scrollController ?? null;
    const activeVirtualScrollController =
      virtualScrollController
      ?? runtimeWindowController?.virtualScrollController
      ?? null;
    if (!activeScrollController || !activeVirtualScrollController) {
      return false;
    }

    const targetRect = getCellLayoutRect(
      rendererModel.frameModel.layout,
      activeCell,
    );
    const viewportSize = measureViewportSize();
    if (
      !targetRect
      || !viewportSize
      || !hasUsableRuntimeViewportSize(viewportSize)
    ) {
      return false;
    }

    const command = activeVirtualScrollController.resolveScrollIntoViewCommand({
      targetRect,
      viewportSize,
    });
    applyGridRootScrollCommand({
      command,
      scrollController: activeScrollController,
    });

    return command.type === "apply-scroll";
  };
  const syncRuntimeSessionScrollTargetIntoView = ({
    notifyViewportChange = true,
  }: {
    notifyViewportChange?: boolean;
  } = {}) => {
    if (status === "disposed" || !rendererSession || !rendererModel) {
      return false;
    }

    const sessionState = rendererSession.getState();
    const shouldFollowSelectionFocus =
      scrollSelectionFocusIntoViewOnNextRefresh;
    const scrollTargetCell = shouldFollowSelectionFocus
      ? rendererSession.selection.getFocusCell()
      : sessionState.selection.activeCell;
    const lastScrollTargetIntoView = shouldFollowSelectionFocus
      ? lastSessionSelectionFocusIntoView
      : lastSessionActiveCellIntoView;
    const layout = rendererModel.frameModel.layout;
    if (
      lastScrollTargetIntoView
      && lastScrollTargetIntoView.activeSheetId
        === sessionState.activeSheetId
      && lastScrollTargetIntoView.col === scrollTargetCell.col
      && lastScrollTargetIntoView.row === scrollTargetCell.row
      && lastScrollTargetIntoView.layout === layout
    ) {
      scrollSelectionFocusIntoViewOnNextRefresh = false;
      return false;
    }

    const activeScrollController =
      runtimeWindowController?.scrollController ?? null;
    const activeVirtualScrollController =
      runtimeWindowController?.virtualScrollController ?? null;
    if (!activeScrollController || !activeVirtualScrollController) {
      return false;
    }

    const targetRect = getCellLayoutRect(layout, scrollTargetCell);
    const viewportSize = measureViewportSize();
    if (
      !targetRect
      || !viewportSize
      || !hasUsableRuntimeViewportSize(viewportSize)
    ) {
      return false;
    }

    const nextScrollTargetIntoView = {
      activeSheetId: sessionState.activeSheetId,
      col: scrollTargetCell.col,
      layout,
      row: scrollTargetCell.row,
    };
    if (isGridRuntimeTargetVisibleInAnyPane(
      targetRect,
      rendererModel.frameModel.renderTransaction,
    )) {
      if (shouldFollowSelectionFocus) {
        lastSessionSelectionFocusIntoView = nextScrollTargetIntoView;
      } else {
        lastSessionActiveCellIntoView = nextScrollTargetIntoView;
      }
      scrollSelectionFocusIntoViewOnNextRefresh = false;
      return false;
    }

    const sync = () =>
      syncActiveCellIntoView({
        activeCell: scrollTargetCell,
        scrollController: activeScrollController,
        virtualScrollController: activeVirtualScrollController,
      });
    const applied = notifyViewportChange
      ? sync()
      : runWithRuntimeViewportChangeListenerSuppressed(sync);
    if (shouldFollowSelectionFocus) {
      lastSessionSelectionFocusIntoView = nextScrollTargetIntoView;
    } else {
      lastSessionActiveCellIntoView = nextScrollTargetIntoView;
    }
    scrollSelectionFocusIntoViewOnNextRefresh = false;

    return applied;
  };
  const hasUsableRuntimeViewportSize = (
    viewportSize: GridViewportSizeSnapshot,
  ): boolean => {
    const renderTransaction = rendererModel?.frameModel.renderTransaction;
    if (!renderTransaction) return false;

    return viewportSize.width > renderTransaction.cornerHeaderRect.width
      && viewportSize.height > renderTransaction.cornerHeaderRect.height;
  };
  const syncWindowState = (
    input: GridRuntimeWindowStateInput,
  ): GridRuntimeWindowState => {
    assertNotDisposed(status);

    const activeSheetId = input.activeSheetId ?? DEFAULT_GRID_RUNTIME_SHEET_ID;
    const splitPanePreference = input.splitPaneSheetId === undefined
      || input.splitPaneSheetId === activeSheetId
      ? input.splitPane?.preference ?? null
      : undefined;
    syncRuntimeSplitPaneSheetState(
      activeSheetId,
      splitPanePreference,
    );
    syncRuntimeActiveSplitPaneScrollFromViewport();
    const resolvedInput: GridRuntimeWindowStateInput = {
      ...input,
      splitPane: runtimeSplitPaneSheetState.model,
    };

    runtimeViewportController.setViewportChangeListener(
      () => {
        syncRuntimeActiveSplitPaneScrollFromViewport();
        input.onViewportChange?.();
      },
    );
    const windowController = resolveRuntimeWindowController(resolvedInput);
    runtimeViewportController.applyMeasuredViewportSize(
      windowController.rootViewportController,
      {
        notify: false,
      },
    );
    const model = windowController.createWindowModel({
      cols: input.cols,
      fallbackSize: getViewportFallbackSize(),
      overscan: input.overscan,
      rows: input.rows,
      viewport: runtimeViewportController.getViewportState(),
    });
    runtimeScrollbarModel = model.scrollbarModel;
    syncRuntimeViewportSizeController();

    return {
      model,
      viewportControllerRevision: runtimeWindowControllerRevision,
    };
  };
  const openContextMenu = (
    nextState: GridRuntimeContextMenuState,
  ): boolean => {
    if (status === "disposed") return false;
    if (isSameContextMenuState(contextMenuState, nextState)) return false;

    contextMenuState = { ...nextState };
    refreshRendererModel?.({ notifySheetOverlay: false });
    runtimePublication.flushRendererModelNotification();
    return true;
  };
  const closeContextMenu = (): boolean => {
    if (status === "disposed" || contextMenuState === null) return false;

    contextMenuState = null;
    refreshRendererModel?.({ notifySheetOverlay: false });
    runtimePublication.flushRendererModelNotification();
    return true;
  };
  const runtimeSessionKeyboardClipboardController:
    GridRuntimeKeyboardClipboardController<TKeyboardEvent, TClipboardEvent> = {
      onCopy: (event) => {
        closeContextMenu();
        const selectionData =
          getRuntimeClipboardSelectionData("copy");
        if (!selectionData) return;

        writeRuntimeClipboardSelectionData(event, selectionData);
        preventRuntimeEventDefault(event);
      },
      onCut: (event) => {
        closeContextMenu();
        const selectionData =
          getRuntimeClipboardSelectionData("cut");
        if (!selectionData) return;

        writeRuntimeClipboardSelectionData(event, selectionData);
        preventRuntimeEventDefault(event);
      },
      onKeyDown: (event) => {
        const input = getRuntimeKeyboardInput(event);
        if (!input) return;

        closeContextMenu();
        const isArrowKey =
          input.key === "ArrowDown"
          || input.key === "ArrowLeft"
          || input.key === "ArrowRight"
          || input.key === "ArrowUp";
        deferRuntimeSessionRefreshToInteractionFrame =
          isArrowKey;
        const previousScrollSelectionFocusIntoView =
          scrollSelectionFocusIntoViewOnNextRefresh;
        scrollSelectionFocusIntoViewOnNextRefresh =
          isArrowKey && Boolean(input.shift);
        let handled = false;
        try {
          handled = rendererInteraction?.handleGridKey(input) ?? false;
          if (handled) {
            preventRuntimeEventDefault(event);
          }
        } finally {
          if (!handled) {
            scrollSelectionFocusIntoViewOnNextRefresh =
              previousScrollSelectionFocusIntoView;
          }
          deferRuntimeSessionRefreshToInteractionFrame = false;
        }
      },
      onPaste: (event) => {
        closeContextMenu();
        if (!pasteRuntimeClipboardData(event)) return;

        preventRuntimeEventDefault(event);
      },
    };
  const syncRuntimeSessionHostState = () => {
    if (status === "disposed") return;
    attachKeyboardClipboardController(
      rendererSession ? runtimeSessionKeyboardClipboardController : null,
    );
    if (!rendererSession) return;

    syncRootFocus({
      isEditingCell: rendererSession.getState().editingCell !== null,
    });
  };
  const setTableResizePreview = (
    preview: TableResizePreview | null,
  ): boolean => {
    if (status === "disposed") return false;
    if (isSameTableResizePreview(tableResizePreview, preview)) return false;

    tableResizePreview = preview;
    refreshRendererModel?.({ notifySheetOverlay: false });
    flushScheduledRepaint();
    return true;
  };
  const setFillPreview = (
    preview: GridFrameFillPreview | null,
  ): boolean => {
    if (status === "disposed") return false;
    if (isSameFillPreview(fillPreview, preview)) return false;

    fillPreview = preview;
    refreshRendererModel?.({ notifySheetOverlay: false });
    flushScheduledRepaint();
    return true;
  };
  const setResizePreview = (
    preview: GridResizePreview | null,
  ): boolean => {
    if (status === "disposed") return false;
    if (isSameResizePreview(resizePreview, preview)) return false;

    resizePreview = preview;
    if (!preview) {
      endRuntimeHeaderResizeDragCursor();
    }
    syncRuntimeSheetOverlayModel();
    runtimePublication.notifySheetOverlayModelListeners();
    return true;
  };
  const runtimeHeaderResizeDragController = createGridResizeDragController<
    GridResizeDragMouseEvent,
    GridResizeDragKeyboardEvent
  >({
    getActions: () => ({
      commitResize: (intent) => {
        const targetIndexes = [...intent.targetIndexes];
        const chromeHeight = rendererModel?.frameModel.renderTransaction
          .cornerHeaderRect?.height ?? 24;
        const zoom = Math.max(
          0.5,
          chromeHeight / 24,
        );
        const semanticSize = intent.size / zoom;
        if (intent.axis === "column") {
          for (const col of targetIndexes) {
            rendererSession?.structural.setColumnWidth(col, semanticSize);
          }
        } else {
          for (const row of targetIndexes) {
            clearRuntimeAutoExpandedRow(row);
          }
          for (const row of targetIndexes) {
            rendererSession?.structural.setRowHeight(row, semanticSize);
          }
        }

        refreshRendererModel?.({ notifySheetOverlay: false });
      },
      getResizeTargetIndexes: getRuntimeResizeTargetIndexes,
      setResizePreview,
    }),
  });
  const runtimeAutofillDragController = createGridAutofillDragController<
    GridFrameFillPreview,
    GridAutofillDragPointerEvent,
    GridAutofillDragKeyboardEvent
  >({
    getActions: () => ({
      canStartAutofillDrag: () => {
        const state = rendererSession?.getState();
        return Boolean(
          rendererSession
          && state
          && !state.editingCell
          && !rendererSession.editor.isFormulaMode(),
        );
      },
      commitAutofill: (target) => {
        if (!rendererSession?.selection.getAutofillPlan(target)) return;

        rendererSession.selection.autofillTo(target);
        refreshRendererModel?.({ notifySheetOverlay: false });
      },
      focusGrid: () => {
        syncRuntimeGridFocus();
      },
      resolvePreview: (target) =>
        rendererSession?.selection.getAutofillPlan(target) ?? null,
      setFillPreview,
    }),
    getCellFromPoint: () => getCellFromPoint,
  });
  const runtimeTableResizeDragController = createGridTableResizeDragController<
    GridTableResizeDragPointerEvent,
    GridTableResizeDragKeyboardEvent
  >({
    getActions: () => ({
      beginTableResizeDrag: beginRuntimeTableResizeDragCursor,
      commitTableResize: (tableId, bounds) => {
        rendererSession?.tables.resize(tableId, bounds);
        refreshRendererModel?.({ notifySheetOverlay: false });
      },
      endTableResizeDrag: endRuntimeTableResizeDragCursor,
      focusGrid: () => {
        syncRuntimeGridFocus();
      },
      setTableResizePreview,
    }),
    getLayout: () => rendererModel?.frameModel.layout ?? EMPTY_GRID_LAYOUT,
    getSheetPointFromPoint: () => getSheetPointFromPoint,
  });

  return {
    attachCanvasElement,
    attachOverlayCanvasElement,
    attachKeyboardClipboardController,
    attachOverlayHostElement,
    attachRootInteractionController,
    attachRootElement,
    attachScrollInteractionController,
    attachSurfaceController,
    closeContextMenu,
    createBodyInteractionHandlers,
    createBodyOverlayInteractionHandlers,
    createCellPointerInteractionHandlers,
    createHeaderInteractionHandlers,
    createTableSelectionInteractionHandlers,
    createSurfaceInteractionModel,
    dispose: () => {
      runtimeHeaderResizeDragController.finishResizeDrag(false);
      cancelScheduledAutoExpandedRowHeightsRecompute();
      cancelScheduledRepaint();
      cancelScheduledScrollbarOverlayHide();
      detachCanvasSurfaceListeners?.();
      detachCanvasSurfaceListeners = null;
      detachRootInteractionListeners?.();
      detachRootInteractionListeners = null;
      detachRootKeyboardClipboardListeners?.();
      detachRootKeyboardClipboardListeners = null;
      detachRootScrollInteractionListeners?.();
      detachRootScrollInteractionListeners = null;
      runtimeViewportController.dispose();
      detachRuntimeSessionInvalidationSubscription();
      endRuntimeTableResizeDragCursor();
      fillPreview = null;
      clearCanvasSurfaceCursor();
      runtimeHostState.clear();
      canvasSurfaceController = null;
      overlayCanvasElement = null;
      contextMenuState = null;
      headerResizeDragCursorTargets = [];
      autoExpandedRowBaseHeights.clear();
      lastAutoExpandedRowHeightsRevisionKey = null;
      autoExpandedRowHeightsRecomputeWasEditing = false;
      keyboardClipboardController = null;
      lastSessionActiveCellIntoView = null;
      lastSessionSelectionFocusIntoView = null;
      scrollSelectionFocusIntoViewOnNextRefresh = false;
      lastRootFocusEditingCell = null;
      refreshRendererModel = null;
      rendererModel = null;
      rendererInteraction = null;
      rendererSession = null;
      runtimeSessionBinding = null;
      runtimeSessionLayoutCache = null;
      runtimeSheetOverlayModel = null;
      runtimeGridSize = {
        cols: 0,
        rows: 0,
      };
      runtimeBodyOverlayCursor = null;
      runtimeHeaderCursor = null;
      runtimeTableSelectionCursor = null;
      runtimePublication.dispose();
      resizePreview = null;
      runtimeRootInteractionSystem = null;
      runtimeScrollController = null;
      runtimeScrollInteractionController = null;
      runtimeScrollbarModel = null;
      runtimeSurfaceController = null;
      runtimeSurfaceCursor = undefined;
      runtimeVirtualScrollController = null;
      runtimeWindowController = null;
      runtimeWindowControllerKey = null;
      runtimeWindowControllerRevision = 0;
      rootInteractionController = null;
      scrollInteractionController = null;
      scrollbarOverlayVisible = false;
      status = "disposed";
      surfaceController = null;
      tableResizeDragCursorTarget = null;
      tableResizeDragPreviousCursor = null;
      tableResizePreview = null;
    },
    getAutofillDragController: () =>
      runtimeAutofillDragController as unknown as GridRootWindowDragController<
        TWindowMouseEvent,
        TKeyboardEvent,
        TWindowPointerEvent
      >,
    getHeaderResizeDragController: () =>
      runtimeHeaderResizeDragController as unknown as GridRootWindowDragController<
        TWindowMouseEvent,
        TKeyboardEvent,
        TWindowPointerEvent
      >,
    getTableResizeDragController: () =>
      runtimeTableResizeDragController as unknown as GridRootWindowDragController<
        TWindowMouseEvent,
        TKeyboardEvent,
        TWindowPointerEvent
      >,
    getCellFromPoint,
    getRendererModel: () => rendererModel,
    getResizePreview: () => resizePreview,
    getSheetPointFromPoint,
    getSheetOverlayModel: () => runtimeSheetOverlayModel,
    getSnapshot: () => runtimeHostState.getSnapshot(rendererModel, status),
    getFillPreview: () => fillPreview,
    getTableResizePreview: () => tableResizePreview,
    getViewportFallbackSize,
    isScrollbarOverlayVisible,
    measureViewportSize,
    refreshViewportSize,
    mount: (input = {}) => {
      status = "mounted";
      attachRootElement(input.rootElement ?? null);
      attachCanvasElement(input.canvasElement ?? null);
      attachOverlayHostElement(input.overlayHostElement ?? null);
    },
    openContextMenu,
    repaint,
    setFillPreview,
    setTableResizePreview,
    showScrollbarOverlay,
    syncInteractionHostActions,
    syncInteractionSystem,
    subscribeRendererModel: runtimePublication.subscribeRendererModel,
    subscribeSheetOverlayModel: runtimePublication.subscribeSheetOverlayModel,
    syncActiveCellIntoView,
    syncHostState,
    syncWindowState,
    update: <
      TReadModel extends CanvasCellSourceReadModel,
      TReadContext,
      TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
      TSort = unknown,
      TFilterMenu = unknown,
      TContextMenuKind = unknown,
      TContextMenuModel = unknown,
    >(
      input: GridRendererRuntimeInput<
        TReadModel,
        TReadContext,
        TFilterTarget,
        TSort,
        TFilterMenu,
        TContextMenuKind,
        TContextMenuModel
      >,
    ) => {
      assertNotDisposed(status);
      cancelScheduledAutoExpandedRowHeightsRecompute();
      detachRuntimeSessionInvalidationSubscription();
      rendererInteraction = null;
      rendererSession = null;
      runtimeSessionBinding = null;
      lastSessionActiveCellIntoView = null;
      lastSessionSelectionFocusIntoView = null;
      scrollSelectionFocusIntoViewOnNextRefresh = false;
      runtimeSessionLayoutCache = null;
      autoExpandedRowBaseHeights.clear();
      lastAutoExpandedRowHeightsRevisionKey = null;
      autoExpandedRowHeightsRecomputeWasEditing = false;
      syncInteractionSystem(null);
      runtimeGridSize = getGridSizeFromLayout(input.input.layout);
      const updateRendererModel = ({
        notifySheetOverlay = true,
      }: GridRuntimeRendererModelRefreshOptions = {}) => {
        const nextInput = createRuntimeRendererInput(input);
        const nextModel = createGridRendererRuntimeModel<
          TReadModel,
          TReadContext,
          TFilterTarget,
          TSort,
          TFilterMenu,
          TContextMenuKind,
          TContextMenuModel
        >(nextInput);
        rendererModel = nextModel;
        syncRuntimeSheetOverlayModel();
        syncRuntimeSessionHostState();
        runtimePublication.requestRendererModelNotification();
        if (notifySheetOverlay) {
          runtimePublication.requestSheetOverlayModelNotification();
        }
        requestRepaint();
        return nextModel;
      };
      refreshRendererModel = updateRendererModel as (
        options?: GridRuntimeRendererModelRefreshOptions,
      ) => GridRendererRuntimeModel;
      return updateRendererModel();
    },
    bindSessionRuntime: <
      TReadModel extends CanvasCellSourceReadModel,
      TReadContext,
      TContextMenuKind = unknown,
      TContextMenuModel = unknown,
    >(
      input: GridRuntimeSessionBinding<
        TReadModel,
        TReadContext,
        TContextMenuKind,
        TContextMenuModel
      >,
    ) => {
      assertNotDisposed(status);
      const nextSession =
        input.session as unknown as GridRuntimeRendererSessionWithCells;
      const sessionChanged = rendererSession !== nextSession;

      runtimeSessionBinding = input as unknown as GridRuntimeBoundSession;
      rendererInteraction = input.interaction;
      rendererSession = nextSession;

      if (sessionChanged) {
        lastSessionActiveCellIntoView = null;
        lastSessionSelectionFocusIntoView = null;
        scrollSelectionFocusIntoViewOnNextRefresh = false;
        runtimeSessionLayoutCache = null;
        autoExpandedRowBaseHeights.clear();
        lastAutoExpandedRowHeightsRevisionKey = null;
        autoExpandedRowHeightsRecomputeWasEditing = false;
      }

      syncRuntimeSessionInvalidationSubscription(input.invalidation);
    },
    updateSessionFrame: <
      TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
      TSort = unknown,
      TFilterMenu = unknown,
      TContextMenuKind = unknown,
      TContextMenuModel = unknown,
    >(
      input: GridRuntimeSessionFrameInput = {},
    ) => {
      assertNotDisposed(status);
      lastAutoExpandedRowHeightsRevisionKey = null;
      const updateRendererModel = ({
        notifySheetOverlay = true,
      }: GridRuntimeRendererModelRefreshOptions = {}) => {
        const binding = getRuntimeSessionBinding<
          CanvasCellSourceReadModel,
          unknown,
          TContextMenuKind,
          TContextMenuModel
        >();
        runtimeGridSize = resolveGridRuntimeSessionGridSize({
          ...input,
          session: binding.session,
        });
        const wasEditingForAutoHeight =
          autoExpandedRowHeightsRecomputeWasEditing;
        const layoutResult = resolveGridRuntimeSessionLayout({
          cache: runtimeSessionLayoutCache,
          layout: input.layout,
          session: binding.session,
          zoom: input.zoom,
        });
        runtimeSessionLayoutCache = layoutResult.cache;
        const syncedScrollTargetBeforeModel = Boolean(
          rendererModel
          && runtimeSplitPaneSheetId === binding.session.getState().activeSheetId
          && rendererModel.frameModel.layout === layoutResult.layout
          && syncRuntimeSessionScrollTargetIntoView({
            notifyViewportChange: false,
          }),
        );
        const createNextModel = () =>
          createGridRendererRuntimeModel<
            CanvasCellSourceReadModel,
            unknown,
            TFilterTarget,
            TSort,
            TFilterMenu,
            TContextMenuKind,
            TContextMenuModel
          >(createRuntimeRendererInput(
            createGridRuntimeSessionRendererInput<
              CanvasCellSourceReadModel,
              unknown,
              TFilterTarget,
              TSort,
              TFilterMenu,
              TContextMenuKind,
              TContextMenuModel
            >({
              binding,
              frameInput: input,
              gridSize: runtimeGridSize,
              layout: layoutResult.layout,
              onViewportChange: () => refreshRendererModel?.(),
              syncWindowState,
            }),
          ));
        let nextModel = createNextModel();
        rendererModel = nextModel;
        syncRuntimeSheetOverlayModel();
        syncRuntimeSessionHostState();
        if (
          !syncedScrollTargetBeforeModel
          && syncRuntimeSessionScrollTargetIntoView({
            notifyViewportChange: false,
          })
        ) {
          nextModel = createNextModel();
          rendererModel = nextModel;
          syncRuntimeSheetOverlayModel();
        }
        syncRuntimeDefaultInteractionSystem();
        runtimePublication.requestRendererModelNotification();
        if (notifySheetOverlay) {
          runtimePublication.requestSheetOverlayModelNotification();
        }
        requestRepaint();
        const isEditingForAutoHeight =
          isRuntimeAutoExpandedRowHeightsRecomputeBlocked();
        autoExpandedRowHeightsRecomputeWasEditing = isEditingForAutoHeight;
        if (
          wasEditingForAutoHeight
          && !isEditingForAutoHeight
          && autoExpandedRowHeightsRecomputeDirty
        ) {
          cancelScheduledAutoExpandedRowHeightsRecompute();
          lastAutoExpandedRowHeightsRevisionKey = null;
          scheduleAutoExpandedRowHeightsRecompute();
        } else {
          scheduleAutoExpandedRowHeightsRecompute();
        }
        return nextModel;
      };
      refreshRendererModel = updateRendererModel as (
        options?: GridRuntimeRendererModelRefreshOptions,
      ) => GridRendererRuntimeModel;
      return updateRendererModel();
    },
  };

  function createRuntimeRendererInput<
    TReadModel extends CanvasCellSourceReadModel,
    TReadContext,
    TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
    TSort = unknown,
    TFilterMenu = unknown,
    TContextMenuKind = unknown,
    TContextMenuModel = unknown,
  >(
    input: GridRendererRuntimeInput<
      TReadModel,
      TReadContext,
      TFilterTarget,
      TSort,
      TFilterMenu,
      TContextMenuKind,
      TContextMenuModel
    >,
  ): GridRendererRuntimeInput<
    TReadModel,
    TReadContext,
    TFilterTarget,
    TSort,
    TFilterMenu,
    TContextMenuKind,
    TContextMenuModel
  > {
    return {
      ...input,
      contextMenu: input.contextMenu
        ? {
            ...input.contextMenu,
            state: contextMenuState as
              | GridRuntimeContextMenuState<TContextMenuKind>
              | null,
          }
        : undefined,
      getGrid: input.getGrid
        ?? (() => createRuntimeGridPointHost(input.input.renderTransaction.viewport)),
      input: {
        ...input.input,
        fillPreview,
        tableResizePreview,
      },
      scrollbarModel: runtimeScrollbarModel ?? input.scrollbarModel,
    };
  }

  function getRuntimeSessionBinding<
    TReadModel extends CanvasCellSourceReadModel,
    TReadContext,
    TContextMenuKind = unknown,
    TContextMenuModel = unknown,
  >(): GridRuntimeSessionBinding<
    TReadModel,
    TReadContext,
    TContextMenuKind,
    TContextMenuModel
  > {
    if (!runtimeSessionBinding) {
      throw new Error("Grid runtime session is not bound");
    }

    return runtimeSessionBinding as unknown as GridRuntimeSessionBinding<
      TReadModel,
      TReadContext,
      TContextMenuKind,
      TContextMenuModel
    >;
  }

  function syncRuntimeSessionInvalidationSubscription(
    source: GridRendererInvalidationSource | null,
  ): void {
    if (runtimeSessionInvalidationSource === source) return;

    detachRuntimeSessionInvalidationSubscription();
    runtimeSessionInvalidationSource = source;
    detachRuntimeSessionInvalidation =
      source?.subscribeRendererInvalidation(
        requestRuntimeRendererModelRefreshFromSession,
      ) ?? null;
  }

  function detachRuntimeSessionInvalidationSubscription(): void {
    cancelScheduledRuntimeSessionRefresh?.();
    cancelScheduledRuntimeSessionRefresh = null;
    detachRuntimeSessionInvalidation?.();
    detachRuntimeSessionInvalidation = null;
    runtimeSessionInvalidationSource = null;
  }

  function requestRuntimeRendererModelRefreshFromSession(): void {
    if (status === "disposed") return;
    if (
      !deferRuntimeSessionRefreshToInteractionFrame
      || !scheduleInteractionRefresh
    ) {
      cancelScheduledRuntimeSessionRefresh?.();
      cancelScheduledRuntimeSessionRefresh = null;
      refreshRuntimeRendererModelFromSession();
      return;
    }
    if (cancelScheduledRuntimeSessionRefresh) return;

    let completedSynchronously = false;
    const cancel = scheduleInteractionRefresh(() => {
      completedSynchronously = true;
      cancelScheduledRuntimeSessionRefresh = null;
      refreshRuntimeRendererModelFromSession();
    });
    cancelScheduledRuntimeSessionRefresh = completedSynchronously
      ? null
      : cancel;
  }

  function withRuntimeSessionRefreshDeferredToInteractionFrame<T>(
    callback: () => T,
  ): T {
    const previous = deferRuntimeSessionRefreshToInteractionFrame;
    deferRuntimeSessionRefreshToInteractionFrame = true;
    try {
      return callback();
    } finally {
      deferRuntimeSessionRefreshToInteractionFrame = previous;
    }
  }

  function refreshRuntimeRendererModelFromSession(): void {
    if (status === "disposed") return;

    refreshRendererModel?.();
    runtimePublication.flushRendererModelNotification();
    runtimePublication.flushSheetOverlayModelNotification();
    flushScheduledRepaint();
  }

  function createRuntimeGridPointHost(viewport: GridVirtualScrollViewport) {
    return createGridVirtualScrollPointHost(
      getGridClientRectHost(runtimeHostState.getRootElement()),
      viewport,
    );
  }

  function syncRuntimeSheetOverlayModel(): void {
    const baseModel = rendererModel?.sheetOverlayModel ?? null;
    if (!baseModel) {
      runtimeSheetOverlayModel = null;
      return;
    }

    const previewModel = createGridResizeOverlayViewModel({
      preview: resizePreview,
      rootRect: getGridResizeOverlayRootRect(
        runtimeHostState.getRootElement(),
      ),
    });
    runtimeSheetOverlayModel = previewModel
      ? {
          ...baseModel,
          resizePreview: previewModel,
        }
      : baseModel;
  }

  function scheduleAutoExpandedRowHeightsRecompute(): void {
    if (status === "disposed") {
      return;
    }
    if (isRuntimeAutoExpandedRowHeightsRecomputeBlocked()) {
      autoExpandedRowHeightsRecomputeDirty = true;
      return;
    }
    if (autoExpandedRowHeightsRecomputeRunning) {
      autoExpandedRowHeightsRecomputeDirty = true;
      return;
    }
    const revisionKey = getRuntimeAutoExpandedRowHeightsRevisionKey();
    if (
      !autoExpandedRowHeightsRecomputeDirty
      && revisionKey !== null
      && revisionKey === lastAutoExpandedRowHeightsRevisionKey
    ) {
      return;
    }
    if (scheduledAutoExpandedRowHeightsCancel) return;

    const run = () => {
      scheduledAutoExpandedRowHeightsCancel = null;
      if (isRuntimeAutoExpandedRowHeightsRecomputeBlocked()) {
        autoExpandedRowHeightsRecomputeDirty = true;
        return;
      }
      autoExpandedRowHeightsRecomputeDirty = false;
      autoExpandedRowHeightsRecomputeRunning = true;
      try {
        recomputeRuntimeAutoExpandedRowHeights();
      } finally {
        autoExpandedRowHeightsRecomputeRunning = false;
        lastAutoExpandedRowHeightsRevisionKey =
          getRuntimeAutoExpandedRowHeightsRevisionKey();
      }
      if (!autoExpandedRowHeightsRecomputeDirty) return;

      autoExpandedRowHeightsRecomputeDirty = false;
      scheduleAutoExpandedRowHeightsRecompute();
    };

    if (scheduleRepaint) {
      let completedSynchronously = false;
      const cancel = scheduleRepaint(() => {
        completedSynchronously = true;
        run();
      });
      scheduledAutoExpandedRowHeightsCancel = completedSynchronously
        ? null
        : cancel;
      return;
    }

    let cancelled = false;
    scheduledAutoExpandedRowHeightsCancel = () => {
      cancelled = true;
    };
    scheduleMicrotask(() => {
      if (!cancelled) run();
    });
  }

  function getRuntimeAutoExpandedRowHeightsRevisionKey(): string | null {
    if (!rendererSession) return null;

    return [
      rendererSession.getState().activeSheetId,
      rendererSession.grid.getDocumentRevision(),
      runtimeGridSize.rows,
      runtimeGridSize.cols,
    ].join(":");
  }

  function isRuntimeAutoExpandedRowHeightsRecomputeBlocked(): boolean {
    return rendererSession?.getState().editingCell != null;
  }

  function recomputeRuntimeAutoExpandedRowHeights(): boolean {
    if (!rendererSession || !rendererModel) return false;

    const measurementHost = getRuntimeResizeMeasurementHost();
    if (!measurementHost) return false;

    const layout = rendererModel.frameModel.layout;
    const changed = recomputeAutoExpandedRowHeightsFromSession({
      autoExpandedRowBaseHeights,
      cols: runtimeGridSize.cols,
      layout,
      measurementHost,
      rows: runtimeGridSize.rows,
      session: rendererSession,
    });
    if (changed) {
      refreshRendererModel?.({ notifySheetOverlay: false });
    }

    return changed;
  }

  function getRuntimeResizeMeasurementHost(): GridResizeMeasurementHost | null {
    return getResizeMeasurementHost?.()
      ?? createGridResizeDomMeasurementHost(getGlobalEventTarget?.("document"));
  }

  function createScrollbarOverlayPaintModel(
    model: GridViewportCanvasModel,
  ): GridViewportCanvasModel {
    if (scrollbarOverlayVisible || !model.scrollbarModel) {
      return model;
    }

    return {
      ...model,
      scrollbarModel: undefined,
    };
  }

  function syncRuntimeRootControllers(
    input: GridRuntimeRootControllerSyncInput<
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent,
      TRootMouseEvent,
      TWindowMouseEvent,
      TKeyboardEvent
    >,
  ): void {
    runtimeRootInteractionSystem = input.interactionSystem;
    attachRootInteractionController(
      input.interactionSystem ? runtimeRootInteractionController : null,
    );
    attachScrollInteractionController(
      resolveRuntimeScrollInteractionController(input),
    );
    attachSurfaceController(
      resolveRuntimeSurfaceController(input.interactionSystem),
    );
  }

  function setRuntimeBodyOverlayCursor(cursor: string | null): void {
    if (status === "disposed" || runtimeBodyOverlayCursor === cursor) return;

    runtimeBodyOverlayCursor = cursor;
    syncCanvasSurfaceCursor();
  }

  function setRuntimeHeaderCursor(cursor: string | null): void {
    if (status === "disposed" || runtimeHeaderCursor === cursor) return;

    runtimeHeaderCursor = cursor;
    syncRootHeaderCursor();
  }

  function setRuntimeTableSelectionCursor(cursor: string | null): void {
    if (status === "disposed" || runtimeTableSelectionCursor === cursor) return;

    runtimeTableSelectionCursor = cursor;
    syncCanvasSurfaceCursor();
  }

  function beginRuntimeHeaderResizeDragCursor(axis: GridResizeAxis): void {
    if (status === "disposed" || headerResizeDragCursorTargets.length > 0) {
      return;
    }

    const cursor = getGridResizeCursor(axis);
    const documentTarget = getGlobalEventTarget?.("document");
    addRuntimeHeaderResizeDragCursorTarget(
      getDocumentElementCursorTarget(documentTarget),
      cursor,
      false,
    );
    addRuntimeHeaderResizeDragCursorTarget(
      getDocumentBodyCursorTarget(documentTarget),
      cursor,
      true,
    );
    addRuntimeHeaderResizeDragCursorTarget(
      getRootCursorTarget(runtimeHostState.getRootElement()),
      cursor,
      false,
    );
  }

  function addRuntimeHeaderResizeDragCursorTarget(
    target: GridRuntimeRootCursorTarget | null,
    cursor: string,
    disableUserSelect: boolean,
  ): void {
    if (!target?.style) return;
    if (
      headerResizeDragCursorTargets.some((snapshot) => snapshot.target === target)
    ) {
      return;
    }

    const previousUserSelect = disableUserSelect
      ? target.style.userSelect ?? ""
      : null;
    headerResizeDragCursorTargets.push({
      previousCursor: target.style.cursor,
      previousUserSelect,
      target,
    });
    target.style.cursor = cursor;
    if (disableUserSelect) {
      target.style.userSelect = "none";
    }
  }

  function endRuntimeHeaderResizeDragCursor(): void {
    for (const {
      previousCursor,
      previousUserSelect,
      target,
    } of headerResizeDragCursorTargets) {
      if (!target.style) continue;
      target.style.cursor = previousCursor;
      if (previousUserSelect !== null) {
        target.style.userSelect = previousUserSelect;
      }
    }
    headerResizeDragCursorTargets = [];
  }

  function beginRuntimeTableResizeDragCursor(): void {
    if (status === "disposed" || tableResizeDragPreviousCursor !== null) return;

    const target =
      getDocumentBodyCursorTarget(getGlobalEventTarget?.("document"))
      ?? getRootCursorTarget(runtimeHostState.getRootElement())
      ?? getCanvasEventTarget(runtimeHostState.getCanvasElement());
    if (!target?.style) return;

    tableResizeDragCursorTarget = target;
    tableResizeDragPreviousCursor = target.style.cursor;
    target.style.cursor = TABLE_RESIZE_DRAG_CURSOR;
  }

  function endRuntimeTableResizeDragCursor(): void {
    const target = tableResizeDragCursorTarget;
    if (target?.style && tableResizeDragPreviousCursor !== null) {
      target.style.cursor = tableResizeDragPreviousCursor;
    }

    tableResizeDragCursorTarget = null;
    tableResizeDragPreviousCursor = null;
  }

  function getRuntimeInteractionResolver(): GridSurfaceInteractionResolver {
    return rendererModel?.surfaceResolverModel.interactionResolver
      ?? createEmptySurfaceInteractionResolver();
  }

  function getRuntimeSelection(): SelectionState {
    return rendererModel?.interactionFrameModel.fillModel.selection
      ?? EMPTY_SELECTION;
  }

  function getRuntimeResizeTargetIndexes(
    axis: GridResizeAxis,
    index: number,
  ): number[] {
    const selection = getRuntimeSelection();
    const targetIndexes = new Set<number>();

    for (const range of selection.ranges) {
      const startRow = Math.min(range.start.row, range.end.row);
      const endRow = Math.max(range.start.row, range.end.row);
      const startCol = Math.min(range.start.col, range.end.col);
      const endCol = Math.max(range.start.col, range.end.col);

      if (axis === "column") {
        if (startRow !== 0 || endRow !== runtimeGridSize.rows - 1) continue;
        for (let col = startCol; col <= endCol; col++) {
          targetIndexes.add(col);
        }
        continue;
      }

      if (startCol !== 0 || endCol !== runtimeGridSize.cols - 1) continue;
      for (let row = startRow; row <= endRow; row++) {
        targetIndexes.add(row);
      }
    }

    if (!targetIndexes.has(index)) {
      return [index];
    }

    return [...targetIndexes].sort((a, b) => a - b);
  }

  function autofitRuntimeHeaderResize(
    axis: GridResizeAxis,
    index: number,
  ): void {
    if (!rendererSession || !rendererModel) return;

    const measurementHost = getRuntimeResizeMeasurementHost();
    if (!measurementHost) return;

    const targetIndexes = getRuntimeResizeTargetIndexes(axis, index);
    for (const targetIndex of targetIndexes) {
      const size = getGridAutoFitSizeFromSession({
        axis,
        cols: runtimeGridSize.cols,
        index: targetIndex,
        layout: createGridRendererLayoutFromSession(rendererSession),
        measurementHost,
        rows: runtimeGridSize.rows,
        session: rendererSession,
      });

      if (axis === "column") {
        rendererSession.structural.setColumnWidth(targetIndex, size);
      } else {
        clearRuntimeAutoExpandedRow(targetIndex);
        rendererSession.structural.setRowHeight(targetIndex, size);
      }
    }

    if (!recomputeRuntimeAutoExpandedRowHeights()) {
      refreshRendererModel?.({ notifySheetOverlay: false });
    }
  }

  function clearRuntimeAutoExpandedRow(row: number): void {
    const activeSheetId = rendererSession?.getState().activeSheetId;
    if (!activeSheetId) return;

    autoExpandedRowBaseHeights.delete(
      createAutoExpandedRowKey(activeSheetId, row),
    );
  }

  function isRuntimeTableSelectionEvent(
    event: GridSurfaceTableSelectionMouseEvent,
  ): boolean {
    return isGridSurfaceTableSelectionEvent({
      clientX: event.clientX,
      clientY: event.clientY,
      formulaMode: rendererSession?.editor.isFormulaMode() ?? false,
      interactionResolver: getRuntimeInteractionResolver(),
    });
  }

  function getRuntimeClipboardSelectionData(
    mode: "copy" | "cut",
  ): GridRendererSessionClipboardSelectionData | null {
    const session = rendererSession;
    if (!session || session.getState().editingCell) return null;

    if (mode === "copy") {
      session.clipboard.copy();
    } else {
      session.clipboard.cut();
    }

    return {
      payload: session.clipboard.getPayload(),
      text: session.clipboard.copySelectionAsTSV(),
    };
  }

  function writeRuntimeClipboardSelectionData(
    event: TClipboardEvent,
    selectionData: GridRendererSessionClipboardSelectionData,
  ): void {
    const clipboardData = getRuntimeClipboardData(event);
    if (!clipboardData) return;

    clipboardData.setData("text/plain", selectionData.text);
    if (selectionData.payload) {
      clipboardData.setData(
        rendererSession?.clipboard.getMimeType() ?? "",
        JSON.stringify(selectionData.payload),
      );
    }
  }

  function pasteRuntimeClipboardData(event: TClipboardEvent): boolean {
    const session = rendererSession;
    if (!session || session.getState().editingCell) return false;

    const clipboardData = getRuntimeClipboardData(event);
    const clipboardMimeType = session.clipboard.getMimeType();
    const richPayload = clipboardData?.getData(clipboardMimeType) ?? "";
    if (richPayload) {
      try {
        session.clipboard.pastePayload(JSON.parse(richPayload));
        return true;
      } catch {
        // Fall back to plain text below.
      }
    }

    const text = clipboardData?.getData("text/plain") ?? "";
    if (text !== "") {
      session.clipboard.pasteText(text);
      return true;
    }

    session.clipboard.paste();
    return true;
  }

  function getRuntimeKeyboardInput(
    event: TKeyboardEvent,
  ): GridRendererSessionKeyInput | null {
    const keyboardEvent = event as GridRuntimeKeyboardEventInput;
    if (typeof keyboardEvent.key !== "string") return null;

    return {
      alt: keyboardEvent.altKey ?? false,
      ...(typeof keyboardEvent.code === "string" ? { code: keyboardEvent.code } : {}),
      ctrl: keyboardEvent.ctrlKey ?? false,
      key: keyboardEvent.key,
      meta: keyboardEvent.metaKey ?? false,
      shift: keyboardEvent.shiftKey ?? false,
    };
  }

  function syncRuntimeGridFocus(focusGrid?: () => void): void {
    if (focusGrid) {
      focusGrid();
    } else {
      rendererInteraction?.focusGrid();
    }
    getRootFocusTarget(runtimeHostState.getRootElement())?.focus();
  }

  function syncRuntimeEditorFocus(
    focusEditor?: () => void,
  ): void {
    if (focusEditor) {
      focusEditor();
    } else {
      rendererInteraction?.focusEditor();
    }
  }

  function getRuntimeEditorRestoreTarget(): GridRuntimeTextInputTarget | null {
    const documentTarget =
      getGlobalEventTarget?.("document") as GridRuntimeActiveElementHost | null
        | undefined;
    return getRuntimeTextInputTarget(
      documentTarget?.activeElement
        ?? (runtimeHostState.getRootElement() as
          | GridRuntimeActiveElementHost
          | null)
          ?.ownerDocument?.activeElement
        ?? null,
    );
  }

  function restoreRuntimeEditorFocus(
    target: GridRuntimeTextInputTarget | null,
    selectionRange: GridRuntimeEditorSelectionRange | null,
  ): void {
    if (!target || typeof target.focus !== "function") return;

    scheduleRuntimeEditorFocusRestore(() => {
      if (
        status === "disposed"
        || target.isConnected === false
        || typeof target.focus !== "function"
      ) {
        return;
      }

      target.focus();
      if (selectionRange && typeof target.setSelectionRange === "function") {
        target.setSelectionRange(selectionRange.start, selectionRange.end);
      }
    });
  }

  function scheduleRuntimeEditorFocusRestore(callback: () => void): void {
    const windowTarget =
      getGlobalEventTarget?.("window") as GridRuntimeAnimationFrameHost | null
        | undefined;
    if (typeof windowTarget?.requestAnimationFrame === "function") {
      windowTarget.requestAnimationFrame(callback);
      return;
    }

    scheduleMicrotask(callback);
  }

  function applyRuntimeHeaderSelectionResult(
    selected: boolean,
    focusGrid?: () => void,
  ): boolean {
    if (!selected) return false;

    syncRuntimeGridFocus(focusGrid);
    refreshRendererModel?.({ notifySheetOverlay: false });
    return true;
  }

  function applyRuntimeHeaderDragIntent({
    focusGrid,
    intent,
  }: {
    focusGrid?: () => void;
    intent: GridHeaderSelectionDragIntent;
  }): void {
    const selected = intent.kind === "extend-column-header-selection"
      ? rendererSession?.selection.extendColumnHeaderSelection(
        intent.col,
        runtimeGridSize.rows,
      )
      : rendererSession?.selection.extendRowHeaderSelection(
        intent.row,
        runtimeGridSize.cols,
      );

    applyRuntimeHeaderSelectionResult(selected ?? false, focusGrid);
  }

  function resolveRuntimeWindowController(
    input: GridRuntimeWindowStateInput,
  ): GridWindowRuntimeController {
    if (
      runtimeWindowController
      && runtimeWindowControllerKey
      && isSameRuntimeWindowControllerKey(runtimeWindowControllerKey, input)
    ) {
      return runtimeWindowController;
    }

    runtimeWindowControllerKey = {
      activeSheetId: input.activeSheetId ?? DEFAULT_GRID_RUNTIME_SHEET_ID,
      chrome: input.chrome,
      freeze: input.freeze,
      layout: input.layout,
    };
    runtimeWindowController = createGridWindowRuntimeController({
      chrome: input.chrome,
      freeze: input.freeze,
      getViewportState: getRuntimeViewportState,
      layout: input.layout,
      splitPane: runtimeSplitPaneSheetState.model,
      updateViewportState: updateRuntimeViewportState,
    });
    runtimeWindowControllerRevision += 1;

    return runtimeWindowController;
  }

  function syncRuntimeSplitPaneSheetState(
    sheetId: string,
    preference: Partial<GridSplitPanePreference> | null | undefined,
  ): void {
    if (runtimeSplitPaneSheetId === sheetId) {
      if (preference !== undefined) {
        syncRuntimeSplitPanePreference(preference);
      }
      return;
    }

    if (runtimeSplitPaneSheetId !== null) {
      syncRuntimeActiveSplitPaneScrollFromViewport();
    }
    const existingState = runtimeSplitPaneStates.get(sheetId);
    if (!existingState && runtimeSplitPaneSheetId !== null) {
      runWithRuntimeViewportChangeListenerSuppressed(() => {
        updateRuntimeViewportState((current) => ({
          ...current,
          scrollLeft: 0,
          scrollTop: 0,
        }));
      });
    }
    runtimeSplitPaneSheetId = sheetId;
    runtimeSplitPaneSheetState = existingState
      ?? createRuntimeSplitPaneSheetState();
    runtimeSplitPaneStates.set(sheetId, runtimeSplitPaneSheetState);
    if (preference !== undefined) {
      syncRuntimeSplitPanePreference(preference);
    }
    restoreRuntimeActiveSplitPaneScrollToViewport();
  }

  function syncRuntimeSplitPanePreference(
    preference: Partial<GridSplitPanePreference> | null,
  ): void {
    const normalized: GridSplitPanePreference = {
      horizontalRatio: normalizeRuntimeSplitRatio(preference?.horizontalRatio),
      verticalRatio: normalizeRuntimeSplitRatio(preference?.verticalRatio),
    };
    const key = `${normalized.horizontalRatio !== null}:${normalized.verticalRatio !== null}`;
    const { model, scrolls } = runtimeSplitPaneSheetState;
    model.preference = normalized;
    if (key === runtimeSplitPaneSheetState.preferenceKey) return;

    runtimeSplitPaneSheetState.preferenceKey = key;
    const current = getRuntimeViewportState();
    for (const paneId of Object.keys(scrolls) as GridSplitPaneId[]) {
      delete scrolls[paneId];
    }

    const hasHorizontal = normalized.horizontalRatio !== null;
    const hasVertical = normalized.verticalRatio !== null;
    const paneIds: GridSplitPaneId[] = hasHorizontal && hasVertical
      ? ["top-left", "top-right", "bottom-left", "bottom-right"]
      : hasHorizontal
        ? ["top", "bottom"]
        : hasVertical
          ? ["left", "right"]
          : ["single"];
    const surfaceWidth = Math.max(0, current.width - (rendererModel?.frameModel
      .renderTransaction.sheetSurfaceRect.left ?? 0));
    const surfaceHeight = Math.max(0, current.height - (rendererModel?.frameModel
      .renderTransaction.sheetSurfaceRect.top ?? 0));
    const rightOffset = surfaceWidth * (normalized.verticalRatio ?? 0);
    const bottomOffset = surfaceHeight * (normalized.horizontalRatio ?? 0);

    for (const paneId of paneIds) {
      scrolls[paneId] = {
        scrollLeft: current.scrollLeft + (paneId.includes("right") || paneId === "right"
          ? rightOffset
          : 0),
        scrollTop: current.scrollTop + (paneId.includes("bottom") || paneId === "bottom"
          ? bottomOffset
          : 0),
      };
    }
    model.activePaneId = paneIds[0] ?? "single";
  }

  function syncRuntimeActiveSplitPaneScrollFromViewport(): void {
    const { model, scrolls } = runtimeSplitPaneSheetState;
    const activePaneId = model.activePaneId ?? "single";
    const viewport = getRuntimeViewportState();
    const splitPane = rendererModel?.frameModel.renderTransaction.splitPane;
    const peers = splitPane?.enabled
      ? getGridSplitPaneAxisPeers(splitPane.panes, activePaneId)
      : { horizontal: [activePaneId], vertical: [activePaneId] };

    for (const paneId of peers.horizontal) {
      const current = scrolls[paneId] ?? {
        scrollLeft: 0,
        scrollTop: 0,
      };
      scrolls[paneId] = {
        ...current,
        scrollLeft: viewport.scrollLeft,
      };
    }
    for (const paneId of peers.vertical) {
      const current = scrolls[paneId] ?? {
        scrollLeft: 0,
        scrollTop: 0,
      };
      scrolls[paneId] = {
        ...current,
        scrollTop: viewport.scrollTop,
      };
    }
  }

  function restoreRuntimeActiveSplitPaneScrollToViewport(): void {
    const { model, scrolls } = runtimeSplitPaneSheetState;
    const activePaneId = model.activePaneId ?? "single";
    const scroll = scrolls[activePaneId];
    if (!scroll) return;
    runWithRuntimeViewportChangeListenerSuppressed(() => {
      updateRuntimeViewportState((current) => ({
        ...current,
        scrollLeft: scroll.scrollLeft,
        scrollTop: scroll.scrollTop,
      }));
    });
  }

  function activateRuntimeSplitPaneAtClientPoint(
    clientX: number,
    clientY: number,
  ): boolean {
    const splitPane = rendererModel?.frameModel.renderTransaction.splitPane;
    if (!splitPane?.enabled) return false;
    const host = getGridClientRectHost(runtimeHostState.getRootElement());
    if (!host) return false;
    const point = getGridClientPoint(host as GridClientPointHost, clientX, clientY);
    const pane = getGridSplitPaneAtPoint(splitPane, point);
    const { model, scrolls } = runtimeSplitPaneSheetState;
    if (!pane || pane.id === model.activePaneId) return false;

    syncRuntimeActiveSplitPaneScrollFromViewport();
    model.activePaneId = pane.id;
    const scroll = scrolls[pane.id] ?? pane.scroll;
    runWithRuntimeViewportChangeListenerSuppressed(() => {
      updateRuntimeViewportState((current) => ({
        ...current,
        scrollLeft: scroll.scrollLeft,
        scrollTop: scroll.scrollTop,
      }));
    });
    return true;
  }

  function resolveRuntimeScrollInteractionController({
    scrollController,
    virtualScrollController,
  }: Pick<
    GridRuntimeRootControllerSyncInput,
    "scrollController" | "virtualScrollController"
  >): GridRuntimeScrollInteractionController | null {
    const activeScrollController =
      scrollController ?? runtimeWindowController?.scrollController ?? null;
    const activeVirtualScrollController =
      virtualScrollController
      ?? runtimeWindowController?.virtualScrollController
      ?? null;
    if (!activeScrollController || !activeVirtualScrollController) {
      runtimeScrollController = null;
      runtimeVirtualScrollController = null;
      runtimeScrollInteractionController = null;
      return null;
    }

    if (
      runtimeScrollInteractionController
      && runtimeScrollController === activeScrollController
      && runtimeVirtualScrollController === activeVirtualScrollController
    ) {
      return runtimeScrollInteractionController;
    }

    runtimeScrollController = activeScrollController;
    runtimeVirtualScrollController = activeVirtualScrollController;
    runtimeScrollInteractionController =
      createGridRootScrollInteractionController({
        onScrollActivity: showScrollbarOverlay,
        scrollbarActive: isScrollbarOverlayVisible,
        scrollController: activeScrollController,
        virtualScrollController: activeVirtualScrollController,
      });

    return runtimeScrollInteractionController;
  }

  function resolveRuntimeSurfaceController(
    interactionSystem: GridRuntimeRootInteractionSystem<
      TRootMouseEvent,
      TWindowMouseEvent,
      TKeyboardEvent,
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent
    > | null,
  ): GridRuntimeSurfaceController<
    TCanvasPointerEvent,
    TCanvasMouseEvent,
    TWindowPointerEvent
  > | null {
    if (!interactionSystem) {
      runtimeSurfaceController = null;
      runtimeSurfaceCursor = undefined;
      return null;
    }

    const surfaceCursor = interactionSystem.surface.surfaceCursor;
    if (
      runtimeSurfaceController
      && runtimeSurfaceCursor === surfaceCursor
    ) {
      return runtimeSurfaceController;
    }

    runtimeSurfaceCursor = surfaceCursor;
    runtimeSurfaceController =
      createGridRootSurfaceElementController<
        TRootMouseEvent,
        TWindowMouseEvent,
        TKeyboardEvent,
        TCanvasPointerEvent,
        TCanvasMouseEvent,
        TWindowPointerEvent
      >({
        controller: runtimeRootInteractionController,
        surfaceCursor,
      });

    return runtimeSurfaceController;
  }

  function bindCanvasSurfaceListeners(): void {
    detachCanvasSurfaceListeners?.();
    detachCanvasSurfaceListeners = null;
    syncCanvasSurfaceCursor();

    const target = getCanvasEventTarget(runtimeHostState.getCanvasElement());
    if (!target || !surfaceController) return;

    const controller = surfaceController;
    const listeners: readonly [
      GridRuntimeCanvasEventType,
      GridRuntimeEventListener,
    ][] = [
      [
        "pointerdown",
        (event) => controller.onPointerDown(event as TCanvasPointerEvent),
      ],
      [
        "pointermove",
        (event) => controller.onPointerMove(event as TCanvasPointerEvent),
      ],
      [
        "pointerleave",
        (event) => controller.onPointerLeave(event as TCanvasPointerEvent),
      ],
      [
        "dblclick",
        (event) => controller.onDoubleClick(event as TCanvasMouseEvent),
      ],
      [
        "contextmenu",
        (event) => controller.onContextMenu(event as TCanvasMouseEvent),
      ],
    ];

    for (const [type, listener] of listeners) {
      target.addEventListener(type, listener);
    }

    detachCanvasSurfaceListeners = () => {
      for (const [type, listener] of listeners) {
        target.removeEventListener(type, listener);
      }
    };
  }

  function bindRootInteractionListeners(): void {
    detachRootInteractionListeners?.();
    detachRootInteractionListeners = null;

    const controller = rootInteractionController;
    if (!controller) return;

    const detachFns: (() => void)[] = [];
    const rootTarget = getRootEventTarget(runtimeHostState.getRootElement());
    if (rootTarget) {
      const listeners = createGridRootElementListeners(controller).map(({
        handler,
        type,
      }): {
        listener: GridRuntimeEventListener;
        type: GridRuntimeRootElementEventType;
      } => ({
        listener: (event) => {
          if (!shouldHandleRootEvent(event)) return;
          handler(event as TRootMouseEvent);
        },
        type,
      }));
      for (const { listener, type } of listeners) {
        rootTarget.addEventListener(type, listener);
      }
      detachFns.push(() => {
        for (const { listener, type } of listeners) {
          rootTarget.removeEventListener(type, listener);
        }
      });
    }

    const globalListeners = createGridRootGlobalListeners(controller);
    for (const { handler, target, type } of globalListeners) {
      const globalTarget = getGlobalEventTarget?.(target);
      if (!globalTarget) continue;
      globalTarget.addEventListener(type, handler as GridRuntimeEventListener);
      detachFns.push(() => {
        globalTarget.removeEventListener(
          type,
          handler as GridRuntimeEventListener,
        );
      });
    }

    detachRootInteractionListeners = () => {
      for (const detach of detachFns) {
        detach();
      }
    };
  }

  function bindRootKeyboardClipboardListeners(): void {
    detachRootKeyboardClipboardListeners?.();
    detachRootKeyboardClipboardListeners = null;

    const controller = keyboardClipboardController;
    if (!controller) return;

    const rootTarget = getRootEventTarget(runtimeHostState.getRootElement());
    if (!rootTarget) return;

    const listeners: readonly [
      GridRuntimeKeyboardClipboardEventType,
      GridRuntimeEventListener,
    ][] = [
      [
        "keydown",
        (event) => {
          if (!shouldHandleRootEvent(event)) return;
          controller.onKeyDown(event as TKeyboardEvent);
        },
      ],
      [
        "copy",
        (event) => {
          if (!shouldHandleRootEvent(event)) return;
          controller.onCopy(event as TClipboardEvent);
        },
      ],
      [
        "cut",
        (event) => {
          if (!shouldHandleRootEvent(event)) return;
          controller.onCut(event as TClipboardEvent);
        },
      ],
      [
        "paste",
        (event) => {
          if (!shouldHandleRootEvent(event)) return;
          controller.onPaste(event as TClipboardEvent);
        },
      ],
    ];

    for (const [type, listener] of listeners) {
      rootTarget.addEventListener(type, listener);
    }

    detachRootKeyboardClipboardListeners = () => {
      for (const [type, listener] of listeners) {
        rootTarget.removeEventListener(type, listener);
      }
    };
  }

  function bindRootScrollInteractionListeners(): void {
    detachRootScrollInteractionListeners?.();
    detachRootScrollInteractionListeners = null;

    const controller = scrollInteractionController;
    if (!controller) return;

    const detachFns: (() => void)[] = [];
    const rootTarget = getRootEventTarget(runtimeHostState.getRootElement());
    if (rootTarget) {
      const wheelListener: GridRuntimeEventListener = (event) => {
        if (!shouldHandleRootEvent(event)) return;
        const wheelEvent = event as GridRootWheelInteractionEvent;
        if (
          typeof wheelEvent.clientX === "number"
          && typeof wheelEvent.clientY === "number"
        ) {
          activateRuntimeSplitPaneAtClientPoint(
            wheelEvent.clientX,
            wheelEvent.clientY,
          );
        }
        controller.onWheel(wheelEvent);
      };
      const pointerDownListener: GridRuntimeEventListener = (event) => {
        if (!shouldHandleRootEvent(event)) return;
        controller.onPointerDownCapture(
          event as GridRootScrollbarPointerDownEvent,
        );
      };

      rootTarget.addEventListener("wheel", wheelListener, {
        passive: false,
      });
      rootTarget.addEventListener("pointerdown", pointerDownListener, true);
      detachFns.push(() => {
        rootTarget.removeEventListener("wheel", wheelListener, {
          passive: false,
        });
        rootTarget.removeEventListener("pointerdown", pointerDownListener, true);
      });
    }

    const documentTarget = getGlobalEventTarget?.("document");
    if (documentTarget) {
      const pointerMoveListener: GridRuntimeEventListener = (event) => {
        controller.onWindowPointerMove(
          event as GridRootScrollbarWindowPointerEvent,
        );
      };
      const pointerUpListener: GridRuntimeEventListener = (event) => {
        controller.onWindowPointerUp(
          event as GridRootScrollbarWindowPointerEvent,
        );
      };
      const pointerCancelListener: GridRuntimeEventListener = (event) => {
        controller.onWindowPointerCancel(
          event as GridRootScrollbarWindowPointerEvent,
        );
      };

      documentTarget.addEventListener("pointermove", pointerMoveListener);
      documentTarget.addEventListener("pointerup", pointerUpListener);
      documentTarget.addEventListener("pointercancel", pointerCancelListener);
      detachFns.push(() => {
        documentTarget.removeEventListener("pointermove", pointerMoveListener);
        documentTarget.removeEventListener("pointerup", pointerUpListener);
        documentTarget.removeEventListener(
          "pointercancel",
          pointerCancelListener,
        );
      });
    }

    detachRootScrollInteractionListeners = () => {
      for (const detach of detachFns) {
        detach();
      }
    };
  }

  function syncRuntimeViewportSizeController({
    force = false,
  }: {
    force?: boolean;
  } = {}): void {
    runtimeViewportController.attachSizeController({
      controller: runtimeHostState.getRootElement()
        ? runtimeWindowController?.rootViewportController ?? null
        : null,
      force,
    });
  }

  function shouldHandleRootEvent(event: unknown): boolean {
    if (isEventPropagationStopped(event)) return false;
    return shouldHandleRootInteractionEvent?.(event) ?? true;
  }

  function cancelScheduledAutoExpandedRowHeightsRecompute(): void {
    scheduledAutoExpandedRowHeightsCancel?.();
    scheduledAutoExpandedRowHeightsCancel = null;
    autoExpandedRowHeightsRecomputeDirty = false;
  }

  function scheduleScrollbarOverlayHideTimer(): void {
    if (!scheduleScrollbarOverlayHide || scrollbarOverlayVisibleMs < 0) {
      return;
    }

    scheduledScrollbarOverlayHideCancel = scheduleScrollbarOverlayHide(() => {
      scheduledScrollbarOverlayHideCancel = null;
      hideScrollbarOverlay();
    }, scrollbarOverlayVisibleMs);
  }

  function cancelScheduledScrollbarOverlayHide(): void {
    scheduledScrollbarOverlayHideCancel?.();
    scheduledScrollbarOverlayHideCancel = null;
  }

  function hideScrollbarOverlay(): boolean {
    if (status === "disposed" || !scrollbarOverlayVisible) return false;

    scrollbarOverlayVisible = false;
    requestRepaint();
    return true;
  }

  function clearCanvasSurfaceCursor(): void {
    const target = getCanvasEventTarget(runtimeHostState.getCanvasElement());
    if (target?.style) {
      target.style.cursor = "";
    }
  }

  function clearRootHeaderCursor(): void {
    const target = getRootCursorTarget(runtimeHostState.getRootElement());
    if (target?.style) {
      target.style.cursor = "";
    }
  }

  function syncRootHeaderCursor(): void {
    const target = getRootCursorTarget(runtimeHostState.getRootElement());
    if (target?.style) {
      target.style.cursor = runtimeHeaderCursor ?? "";
    }
  }

  function syncCanvasSurfaceCursor(): void {
    const target = getCanvasEventTarget(runtimeHostState.getCanvasElement());
    if (target?.style) {
      target.style.cursor =
        runtimeBodyOverlayCursor
        ?? runtimeTableSelectionCursor
        ?? surfaceController?.surfaceCursor
        ?? "";
    }
  }
}

function getGridClientRectHost(element: unknown): GridClientRectHost | null {
  if (
    !element
    || typeof element !== "object"
    || !("getBoundingClientRect" in element)
    || typeof element.getBoundingClientRect !== "function"
  ) {
    return null;
  }

  return element as GridClientRectHost;
}

function getGridResizeOverlayRootRect(
  element: unknown,
): GridResizeOverlayRootRect | null {
  const host = getGridRuntimeViewportMeasurementHost(element);
  if (!host) return null;

  const rect = host.getBoundingClientRect();
  if (
    typeof rect.left !== "number"
    || typeof rect.top !== "number"
    || typeof rect.width !== "number"
    || typeof rect.height !== "number"
  ) {
    return null;
  }

  return {
    height: rect.height,
    left: rect.left,
    top: rect.top,
    width: rect.width,
  };
}

function isSameTableResizePreview(
  current: TableResizePreview | null,
  next: TableResizePreview | null,
): boolean {
  if (current === next) return true;
  if (!current || !next) return false;

  return current.tableId === next.tableId
    && current.bounds.topLeft.row === next.bounds.topLeft.row
    && current.bounds.topLeft.col === next.bounds.topLeft.col
    && current.bounds.bottomRight.row === next.bounds.bottomRight.row
    && current.bounds.bottomRight.col === next.bounds.bottomRight.col;
}

function isSameResizePreview(
  current: GridResizePreview | null,
  next: GridResizePreview | null,
): boolean {
  if (current === next) return true;
  if (!current || !next) return false;

  return current.axis === next.axis
    && current.currentClientPos === next.currentClientPos
    && current.size === next.size;
}

function isSameFillPreview(
  current: GridFrameFillPreview | null,
  next: GridFrameFillPreview | null,
): boolean {
  if (current === next) return true;
  if (!current || !next) return false;

  return current.expanded.topLeft.row === next.expanded.topLeft.row
    && current.expanded.topLeft.col === next.expanded.topLeft.col
    && current.expanded.bottomRight.row === next.expanded.bottomRight.row
    && current.expanded.bottomRight.col === next.expanded.bottomRight.col;
}

function assertNotDisposed(status: GridRuntimeStatus) {
  if (status === "disposed") {
    throw new Error("Cannot use a disposed grid runtime");
  }
}

function isSameRuntimeWindowControllerKey(
  key: GridRuntimeWindowControllerKey,
  input: GridRuntimeWindowStateInput,
): boolean {
  return key.activeSheetId === (input.activeSheetId ?? DEFAULT_GRID_RUNTIME_SHEET_ID)
    && key.chrome === input.chrome
    && key.layout === input.layout
    && isSameRuntimeWindowFreeze(key.freeze, input.freeze);
}

function isSameContextMenuState(
  a: GridRuntimeContextMenuState | null,
  b: GridRuntimeContextMenuState | null,
): boolean {
  return a?.kind === b?.kind
    && a?.x === b?.x
    && a?.y === b?.y;
}

function isSameRuntimeWindowFreeze(
  a: GridRuntimeWindowControllerKey["freeze"],
  b: GridRuntimeWindowControllerKey["freeze"],
): boolean {
  return (a?.frozenColumns ?? 0) === (b?.frozenColumns ?? 0)
    && (a?.frozenRows ?? 0) === (b?.frozenRows ?? 0)
    && (a?.height ?? 0) === (b?.height ?? 0)
    && (a?.width ?? 0) === (b?.width ?? 0);
}

function createRuntimeSplitPaneSheetState(): GridRuntimeSplitPaneSheetState {
  const scrolls: GridSplitPaneScrollPositions = {};
  return {
    model: {
      activePaneId: "single",
      preference: null,
      scrolls,
    },
    preferenceKey: "none",
    scrolls,
  };
}

function isGridRuntimeTargetVisibleInAnyPane(
  target: LayoutRect,
  transaction: GridRenderTransaction,
): boolean {
  return transaction.cellPanes.some((pane) => {
    const viewport = pane.sheetViewport;
    return target.left < viewport.left + viewport.width
      && target.left + target.width > viewport.left
      && target.top < viewport.top + viewport.height
      && target.top + target.height > viewport.top;
  });
}

function normalizeRuntimeSplitRatio(value: number | null | undefined): number | null {
  if (value === null || value === undefined || !Number.isFinite(value)) return null;
  return Math.max(0.05, Math.min(value, 0.95));
}

function getCanvasEventTarget(
  element: GridCanvasSurface | null,
): GridRuntimeCanvasEventTarget | null {
  const candidate = element as Partial<GridRuntimeCanvasEventTarget> | null;
  if (
    !candidate
    || typeof candidate.addEventListener !== "function"
    || typeof candidate.removeEventListener !== "function"
  ) {
    return null;
  }

  return candidate as GridRuntimeCanvasEventTarget;
}

function getRootEventTarget(
  element: unknown,
): GridRuntimeRootElementEventTarget | null {
  const candidate = element as Partial<GridRuntimeRootElementEventTarget> | null;
  if (
    !candidate
    || typeof candidate.addEventListener !== "function"
    || typeof candidate.removeEventListener !== "function"
  ) {
    return null;
  }

  return candidate as GridRuntimeRootElementEventTarget;
}

function getRootFocusTarget(element: unknown): GridRuntimeRootFocusTarget | null {
  const candidate = element as Partial<GridRuntimeRootFocusTarget> | null;
  if (!candidate || typeof candidate.focus !== "function") {
    return null;
  }

  return candidate as GridRuntimeRootFocusTarget;
}

function hasRuntimeActiveTextInput(rootElement: unknown): boolean {
  const documentHost =
    (rootElement as GridRuntimeActiveElementHost | null)?.ownerDocument ?? null;
  return Boolean(getRuntimeTextInputTarget(documentHost?.activeElement));
}

function getRuntimeTextInputTarget(target: unknown): GridRuntimeTextInputTarget | null {
  const candidate = target as GridRuntimeTextInputTarget | null;
  if (
    !candidate
    || candidate.isConnected === false
    || typeof candidate.matches !== "function"
    || !candidate.matches("input, textarea, [contenteditable='true']")
  ) {
    return null;
  }

  return candidate;
}

function getRuntimeClipboardData(
  event: unknown,
): GridRuntimeClipboardDataTransfer | null {
  const candidate =
    (event as GridRuntimeClipboardEventInput | null)?.clipboardData ?? null;
  if (
    !candidate
    || typeof candidate.getData !== "function"
    || typeof candidate.setData !== "function"
  ) {
    return null;
  }

  return candidate;
}

function preventRuntimeEventDefault(event: unknown): void {
  const candidate = event as { preventDefault?: unknown } | null;
  if (typeof candidate?.preventDefault === "function") {
    candidate.preventDefault();
  }
}

function getRootCursorTarget(element: unknown): GridRuntimeRootCursorTarget | null {
  const candidate = element as Partial<GridRuntimeRootCursorTarget> | null;
  if (!candidate || !candidate.style) {
    return null;
  }

  return candidate as GridRuntimeRootCursorTarget;
}

function getDocumentBodyCursorTarget(
  documentTarget: unknown,
): GridRuntimeRootCursorTarget | null {
  const candidate = documentTarget as
    | Partial<{ body: unknown }>
    | null;
  if (!candidate || !("body" in candidate)) {
    return null;
  }

  return getRootCursorTarget(candidate.body);
}

function getDocumentElementCursorTarget(
  documentTarget: unknown,
): GridRuntimeRootCursorTarget | null {
  const candidate = documentTarget as
    | Partial<{ documentElement: unknown }>
    | null;
  if (!candidate || !("documentElement" in candidate)) {
    return null;
  }

  return getRootCursorTarget(candidate.documentElement);
}

function getGridSizeFromLayout(
  layout: GridLayoutMetrics,
): { rows: number; cols: number } {
  return {
    cols: Math.max(0, layout.columnBoundaries.length - 1),
    rows: Math.max(0, layout.rowBoundaries.length - 1),
  };
}

function createEmptySurfaceInteractionResolver(): GridSurfaceInteractionResolver {
  return {
    getBodyOverlayHit: () => null,
    getCellFromPoint: () => null,
    getColumnHeaderFromPoint: () => null,
    getHeaderHit: () => null,
    getRowHeaderFromPoint: () => null,
    getSheetPointFromPoint: () => null,
    getTableSelectionHit: () => null,
  };
}

function scheduleMicrotask(callback: () => void): void {
  const host = globalThis as {
    queueMicrotask?: (callback: () => void) => void;
  };
  if (typeof host.queueMicrotask === "function") {
    host.queueMicrotask(callback);
    return;
  }

  Promise.resolve().then(callback);
}

function isEventPropagationStopped(event: unknown): boolean {
  return Boolean(
    event
      && typeof event === "object"
      && "cancelBubble" in event
      && event.cancelBubble,
  );
}
