import type {
  CellCoord,
  SelectionState,
} from "@msheet/core/types";
import {
  getCellLayoutRect,
  type GridLayoutMetrics,
  type LayoutOverscan,
} from "@msheet/grid-layout";
import {
  createGridVirtualScrollPointHost,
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
  createGridRendererLayoutFromSession,
  createGridRendererLayoutKeyFromSession,
  createGridRendererInputFromSession,
  createGridRendererWindowStateInputFromSession,
  getGridRendererGridSizeFromSession,
  type GridRendererInteractionSession,
  type GridRendererInvalidationSource,
  type GridRendererSession,
  type GridRendererSessionClipboardSelectionData,
  type GridRendererSessionKeyInput,
  type GridRendererSessionWithCells,
} from "./grid-renderer-session";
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
import type {
  GridRootViewportStateUpdate,
  GridRootViewportStateUpdater,
} from "./grid-root-viewport-controller";
import {
  createGridViewportState,
  type GridViewportSizeSnapshot,
  type GridViewportState,
} from "./grid-viewport-state";
import {
  createGridWindowRuntimeController,
  type GridWindowRuntimeController,
} from "./grid-window-runtime-controller";
import {
  createGridAutofillDragController,
  type GridAutofillDragKeyboardEvent,
  type GridAutofillDragMouseEvent,
} from "./grid-autofill-drag-controller";
import {
  createGridTableResizeDragController,
  type GridTableResizeDragKeyboardEvent,
  type GridTableResizeDragMouseEvent,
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
  RenderSurfaceChrome,
  SheetPoint,
} from "./transaction";

const DEFAULT_SCROLLBAR_OVERLAY_VISIBLE_MS = 900;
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

export type GridRuntimeStatus = "idle" | "mounted" | "disposed";
export type GridRuntimeRepaintCallback = () => void;
export type GridRuntimeRepaintCancel = () => void;
export type GridRuntimeRepaintScheduler = (
  callback: GridRuntimeRepaintCallback,
) => GridRuntimeRepaintCancel;
export type GridRuntimeTimeoutCallback = () => void;
export type GridRuntimeTimeoutCancel = () => void;
export type GridRuntimeTimeoutScheduler = (
  callback: GridRuntimeTimeoutCallback,
  delayMs: number,
) => GridRuntimeTimeoutCancel;
export type GridRuntimeResizeMeasurementHostProvider =
  () => GridResizeMeasurementHost | null;
export type GridRuntimeGlobalEventTargetName = "document" | "window";
export type GridRuntimeGlobalEventTargetProvider = (
  target: GridRuntimeGlobalEventTargetName,
) => GridRuntimeEventTarget | null;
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
export type GridRuntimeViewportFallbackSizeProvider =
  () => GridViewportSizeSnapshot;
interface GridRuntimeViewportSizeController {
  applySize: (size: GridViewportSizeSnapshot) => void;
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
export type GridRuntimeRendererModelListener = () => void;
export type GridRuntimeSheetOverlayModelListener = () => void;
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
  rows?: number;
}

export interface GridRuntimeWindowState {
  model: GridWindowModel;
  viewportControllerRevision: number;
}

interface GridRuntimeWindowControllerKey {
  chrome: RenderSurfaceChrome;
  freeze?: Pick<
    FreezePaneMetrics,
    "frozenColumns" | "frozenRows" | "height" | "width"
  >;
  layout: GridLayoutMetrics;
}

interface GridRuntimeSessionActiveCellIntoViewSnapshot {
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
export type GridRuntimeEventListener = (event: unknown) => void;
export type GridRuntimeEventListenerOptions =
  | boolean
  | {
      capture?: boolean;
      passive?: boolean;
    };

export interface GridRuntimeEventTarget {
  addEventListener: (
    type: string,
    listener: GridRuntimeEventListener,
    options?: GridRuntimeEventListenerOptions,
  ) => void;
  removeEventListener: (
    type: string,
    listener: GridRuntimeEventListener,
    options?: GridRuntimeEventListenerOptions,
  ) => void;
}

interface GridRuntimeCanvasEventTarget extends GridRuntimeEventTarget {
  style?: {
    cursor: string;
  };
}

type GridRuntimeRootElementEventTarget = GridRuntimeEventTarget;
interface GridRuntimeViewportMeasurementHost {
  getBoundingClientRect: () => GridRuntimeViewportMeasurementRect;
}
interface GridRuntimeViewportMeasurementRect {
  height: number;
  left?: number;
  top?: number;
  width: number;
}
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

export interface GridRuntimeMountInput<
  TRootElement,
  TCanvasElement,
  TOverlayHostElement,
> {
  canvasElement?: TCanvasElement | null;
  overlayHostElement?: TOverlayHostElement | null;
  rootElement?: TRootElement | null;
}

export interface GridRuntimeSnapshot<
  TRootElement,
  TCanvasElement,
  TOverlayHostElement,
> {
  canvasElement: TCanvasElement | null;
  overlayHostElement: TOverlayHostElement | null;
  rendererModel: GridRendererRuntimeModel | null;
  rootElement: TRootElement | null;
  status: GridRuntimeStatus;
}

export interface GridRuntimeOptions {
  getGlobalEventTarget?: GridRuntimeGlobalEventTargetProvider;
  getPixelRatio?: GridViewportCanvasPixelRatioProvider;
  getResizeMeasurementHost?: GridRuntimeResizeMeasurementHostProvider;
  getViewportFallbackSize?: GridRuntimeViewportFallbackSizeProvider;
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
    TKeyboardEvent
  >;
  getHeaderResizeDragController: () => GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent
  >;
  getTableResizeDragController: () => GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent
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
  getGlobalEventTarget,
  getPixelRatio,
  getResizeMeasurementHost,
  getViewportFallbackSize = getDefaultViewportFallbackSize,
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
  let canvasElement: TCanvasElement | null = null;
  let canvasSurfaceController: GridViewportCanvasSurfaceController | null = null;
  let detachCanvasSurfaceListeners: (() => void) | null = null;
  let detachRootInteractionListeners: (() => void) | null = null;
  let detachRootKeyboardClipboardListeners: (() => void) | null = null;
  let detachRootScrollInteractionListeners: (() => void) | null = null;
  let detachViewportSizeListeners: (() => void) | null = null;
  let fillPreview: GridFrameFillPreview | null = null;
  let keyboardClipboardController:
    | GridRuntimeKeyboardClipboardController<TKeyboardEvent, TClipboardEvent>
    | null = null;
  let lastRootFocusEditingCell: boolean | null = null;
  let overlayHostElement: TOverlayHostElement | null = null;
  let repaintRequested = false;
  let rendererModel: GridRendererRuntimeModel | null = null;
  let rendererInteraction: GridRendererInteractionSession | null = null;
  let rendererSession: GridRuntimeRendererSessionWithCells | null = null;
  let runtimeSessionBinding: GridRuntimeBoundSession | null = null;
  let lastSessionActiveCellIntoView:
    GridRuntimeSessionActiveCellIntoViewSnapshot | null = null;
  let runtimeSessionLayoutCache: {
    key: string;
    layout: GridLayoutMetrics;
  } | null = null;
  let runtimeSessionInvalidationSource: GridRendererInvalidationSource | null = null;
  let detachRuntimeSessionInvalidation: (() => void) | null = null;
  let runtimeSheetOverlayModel: GridRuntimeSheetOverlayModel | null = null;
  let runtimeGridSize: { rows: number; cols: number } = {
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
  const rendererModelListeners =
    new Set<GridRuntimeRendererModelListener>();
  const sheetOverlayModelListeners =
    new Set<GridRuntimeSheetOverlayModelListener>();
  let rendererModelNotificationQueued = false;
  let sheetOverlayModelNotificationQueued = false;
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
  let runtimeViewportState = createGridViewportState();
  let runtimeViewportChangeListener: (() => void) | null = null;
  let runtimeViewportChangeListenerSuppressed = false;
  let runtimeWindowController: GridWindowRuntimeController | null = null;
  let runtimeWindowControllerKey:
    | GridRuntimeWindowControllerKey
    | null = null;
  let runtimeWindowControllerRevision = 0;
  let rootInteractionController: GridRuntimeRootInteractionController<
    TRootMouseEvent,
    TWindowMouseEvent,
    TKeyboardEvent,
    TCanvasPointerEvent,
    TCanvasMouseEvent,
    TWindowPointerEvent
  > | null = null;
  let rootElement: TRootElement | null = null;
  let scheduledRepaintCancel: GridRuntimeRepaintCancel | null = null;
  let scheduledScrollbarOverlayHideCancel:
    | GridRuntimeTimeoutCancel
    | null = null;
  let scrollInteractionController:
    | GridRuntimeScrollInteractionController
    | null = null;
  let scrollbarOverlayVisible = false;
  let status: GridRuntimeStatus = "idle";
  const autoExpandedRowBaseHeights = new Map<string, number>();
  let scheduledAutoExpandedRowHeightsCancel:
    | GridRuntimeRepaintCancel
    | null = null;
  let autoExpandedRowHeightsRecomputeDirty = false;
  let autoExpandedRowHeightsRecomputeWasEditing = false;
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
  let viewportSizeController: GridRuntimeViewportSizeController | null = null;

  const attachRootElement = (element: TRootElement | null) => {
    if (status === "disposed") return;
    if (rootElement !== element) {
      lastRootFocusEditingCell = null;
    }
    detachRootInteractionListeners?.();
    detachRootInteractionListeners = null;
    detachRootKeyboardClipboardListeners?.();
    detachRootKeyboardClipboardListeners = null;
    detachRootScrollInteractionListeners?.();
    detachRootScrollInteractionListeners = null;
    clearRootHeaderCursor();
    rootElement = element;
    syncRootHeaderCursor();
    if (resizePreview) {
      syncRuntimeSheetOverlayModel();
      requestSheetOverlayModelNotification();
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
    canvasElement = element;
    canvasSurfaceController = element
      ? createGridViewportCanvasSurfaceController({
          canvas: element,
          getPixelRatio,
        })
      : null;
    bindCanvasSurfaceListeners();
    requestRepaint();
  };
  const attachOverlayHostElement = (element: TOverlayHostElement | null) => {
    if (status === "disposed") return;
    overlayHostElement = element;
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
  const attachViewportSizeController = ({
    controller,
    force = false,
    measure = true,
  }: {
    controller: GridRuntimeViewportSizeController | null;
    force?: boolean;
    measure?: boolean;
  }) => {
    if (status === "disposed") return;
    if (!force && viewportSizeController === controller) return;

    viewportSizeController = controller;
    bindViewportSizeListeners({ measure });
  };
  const getRuntimeViewportState = () => runtimeViewportState;
  const updateRuntimeViewportState: GridRootViewportStateUpdater = (
    update: GridRootViewportStateUpdate,
  ) => {
    if (status === "disposed") return;
    const next = update(runtimeViewportState);
    if (isSameRuntimeViewportState(runtimeViewportState, next)) return;

    runtimeViewportState = next;
    if (!runtimeViewportChangeListenerSuppressed) {
      runtimeViewportChangeListener?.();
    }
  };
  const syncRootFocus = ({ isEditingCell }: { isEditingCell: boolean }) => {
    if (status === "disposed") return;
    if (lastRootFocusEditingCell === null) {
      lastRootFocusEditingCell = isEditingCell;
      return;
    }

    const shouldSyncFocus = lastRootFocusEditingCell !== isEditingCell;
    lastRootFocusEditingCell = isEditingCell;
    if (!shouldSyncFocus || isEditingCell) return;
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
  ) =>
    rendererModel?.surfaceResolverModel.getCellFromPoint(
      clientX,
      clientY,
      clampToGrid,
    ) ?? null;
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

            rendererSession.editor.doubleClickCell(coord);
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
          beginPointerDrag: (coord, shift, additive) => {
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

            rendererInteraction?.pointerDownOnCell(coord, shift, additive);
            refreshRendererModel?.({ notifySheetOverlay: false });

            return {
              editorSelectionRange,
              shouldRestoreEditorFocus,
            };
          },
          pointerMoveToCell: (coord) => {
            rendererInteraction?.pointerMoveToCell(coord);
            refreshRendererModel?.({ notifySheetOverlay: false });
          },
          pointerUp: () => {
            rendererInteraction?.pointerUp();
            refreshRendererModel?.({ notifySheetOverlay: false });
          },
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
      TKeyboardEvent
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
    if (!targetRect || !viewportSize) return false;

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
  const syncRuntimeSessionActiveCellIntoView = ({
    notifyViewportChange = true,
  }: {
    notifyViewportChange?: boolean;
  } = {}) => {
    if (status === "disposed" || !rendererSession || !rendererModel) {
      return false;
    }

    const sessionState = rendererSession.getState();
    const { activeCell } = sessionState.selection;
    const layout = rendererModel.frameModel.layout;
    if (
      lastSessionActiveCellIntoView
      && lastSessionActiveCellIntoView.activeSheetId
        === sessionState.activeSheetId
      && lastSessionActiveCellIntoView.col === activeCell.col
      && lastSessionActiveCellIntoView.row === activeCell.row
      && lastSessionActiveCellIntoView.layout === layout
    ) {
      return false;
    }

    const activeScrollController =
      runtimeWindowController?.scrollController ?? null;
    const activeVirtualScrollController =
      runtimeWindowController?.virtualScrollController ?? null;
    if (!activeScrollController || !activeVirtualScrollController) {
      return false;
    }

    const targetRect = getCellLayoutRect(layout, activeCell);
    const viewportSize = measureViewportSize();
    if (!targetRect || !viewportSize) return false;

    const sync = () =>
      syncActiveCellIntoView({
        activeCell,
        scrollController: activeScrollController,
        virtualScrollController: activeVirtualScrollController,
      });
    const applied = notifyViewportChange
      ? sync()
      : runWithRuntimeViewportChangeListenerSuppressed(sync);
    lastSessionActiveCellIntoView = {
      activeSheetId: sessionState.activeSheetId,
      col: activeCell.col,
      layout,
      row: activeCell.row,
    };

    return applied;
  };
  const syncWindowState = (
    input: GridRuntimeWindowStateInput,
  ): GridRuntimeWindowState => {
    assertNotDisposed(status);

    runtimeViewportChangeListener = input.onViewportChange ?? null;
    const windowController = resolveRuntimeWindowController(input);
    applyMeasuredViewportSize(windowController.rootViewportController, {
      notify: false,
    });
    const model = windowController.createWindowModel({
      cols: input.cols,
      fallbackSize: getViewportFallbackSize(),
      overscan: input.overscan,
      rows: input.rows,
      viewport: runtimeViewportState,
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
    flushRendererModelNotification();
    return true;
  };
  const closeContextMenu = (): boolean => {
    if (status === "disposed" || contextMenuState === null) return false;

    contextMenuState = null;
    refreshRendererModel?.({ notifySheetOverlay: false });
    flushRendererModelNotification();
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
        if (rendererInteraction?.handleGridKey(input)) {
          preventRuntimeEventDefault(event);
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
    notifySheetOverlayModelListeners();
    return true;
  };
  const runtimeHeaderResizeDragController = createGridResizeDragController<
    GridResizeDragMouseEvent,
    GridResizeDragKeyboardEvent
  >({
    getActions: () => ({
      commitResize: (intent) => {
        const targetIndexes = [...intent.targetIndexes];
        if (intent.axis === "column") {
          for (const col of targetIndexes) {
            rendererSession?.structural.setColumnWidth(col, intent.size);
          }
        } else {
          for (const row of targetIndexes) {
            clearRuntimeAutoExpandedRow(row);
          }
          for (const row of targetIndexes) {
            rendererSession?.structural.setRowHeight(row, intent.size);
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
    GridAutofillDragMouseEvent,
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
    GridTableResizeDragMouseEvent,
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
      detachViewportSizeListeners?.();
      detachViewportSizeListeners = null;
      detachRuntimeSessionInvalidationSubscription();
      endRuntimeTableResizeDragCursor();
      fillPreview = null;
      clearCanvasSurfaceCursor();
      canvasElement = null;
      canvasSurfaceController = null;
      contextMenuState = null;
      headerResizeDragCursorTargets = [];
      autoExpandedRowBaseHeights.clear();
      autoExpandedRowHeightsRecomputeWasEditing = false;
      keyboardClipboardController = null;
      lastSessionActiveCellIntoView = null;
      lastRootFocusEditingCell = null;
      overlayHostElement = null;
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
      rendererModelListeners.clear();
      rendererModelNotificationQueued = false;
      resizePreview = null;
      sheetOverlayModelListeners.clear();
      sheetOverlayModelNotificationQueued = false;
      runtimeRootInteractionSystem = null;
      runtimeScrollController = null;
      runtimeScrollInteractionController = null;
      runtimeScrollbarModel = null;
      runtimeSurfaceController = null;
      runtimeSurfaceCursor = undefined;
      runtimeVirtualScrollController = null;
      runtimeViewportChangeListener = null;
      runtimeViewportState = createGridViewportState();
      runtimeWindowController = null;
      runtimeWindowControllerKey = null;
      runtimeWindowControllerRevision = 0;
      rootInteractionController = null;
      rootElement = null;
      scrollInteractionController = null;
      scrollbarOverlayVisible = false;
      status = "disposed";
      surfaceController = null;
      tableResizeDragCursorTarget = null;
      tableResizeDragPreviousCursor = null;
      tableResizePreview = null;
      viewportSizeController = null;
    },
    getAutofillDragController: () =>
      runtimeAutofillDragController as unknown as GridRootWindowDragController<
        TWindowMouseEvent,
        TKeyboardEvent
      >,
    getHeaderResizeDragController: () =>
      runtimeHeaderResizeDragController as unknown as GridRootWindowDragController<
        TWindowMouseEvent,
        TKeyboardEvent
      >,
    getTableResizeDragController: () =>
      runtimeTableResizeDragController as unknown as GridRootWindowDragController<
        TWindowMouseEvent,
        TKeyboardEvent
      >,
    getCellFromPoint,
    getRendererModel: () => rendererModel,
    getResizePreview: () => resizePreview,
    getSheetPointFromPoint,
    getSheetOverlayModel: () => runtimeSheetOverlayModel,
    getSnapshot: () => ({
      canvasElement,
      overlayHostElement,
      rendererModel,
      rootElement,
      status,
    }),
    getFillPreview: () => fillPreview,
    getTableResizePreview: () => tableResizePreview,
    getViewportFallbackSize,
    isScrollbarOverlayVisible,
    measureViewportSize,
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
    subscribeRendererModel: (listener) => {
      if (status === "disposed") return () => undefined;
      rendererModelListeners.add(listener);
      return () => {
        rendererModelListeners.delete(listener);
      };
    },
    subscribeSheetOverlayModel: (listener) => {
      if (status === "disposed") return () => undefined;
      sheetOverlayModelListeners.add(listener);
      return () => {
        sheetOverlayModelListeners.delete(listener);
      };
    },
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
      runtimeSessionLayoutCache = null;
      autoExpandedRowBaseHeights.clear();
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
        requestRendererModelNotification();
        if (notifySheetOverlay) {
          requestSheetOverlayModelNotification();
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
        runtimeSessionLayoutCache = null;
        autoExpandedRowBaseHeights.clear();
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
      const boundSession = getRuntimeSessionBinding<
        CanvasCellSourceReadModel,
        unknown,
        TContextMenuKind,
        TContextMenuModel
      >();
      runtimeGridSize = resolveGridRuntimeSessionGridSize({
        ...input,
        session: boundSession.session,
      });
      const updateRendererModel = ({
        notifySheetOverlay = true,
      }: GridRuntimeRendererModelRefreshOptions = {}) => {
        const binding = getRuntimeSessionBinding<
          CanvasCellSourceReadModel,
          unknown,
          TContextMenuKind,
          TContextMenuModel
        >();
        const wasEditingForAutoHeight =
          autoExpandedRowHeightsRecomputeWasEditing;
        const createNextModel = () =>
          createGridRendererRuntimeModel<
            CanvasCellSourceReadModel,
            unknown,
            TFilterTarget,
            TSort,
            TFilterMenu,
            TContextMenuKind,
            TContextMenuModel
          >(createRuntimeRendererInputFromSession<
            CanvasCellSourceReadModel,
            unknown,
            TFilterTarget,
            TSort,
            TFilterMenu,
            TContextMenuKind,
            TContextMenuModel
          >(binding, input));
        let nextModel = createNextModel();
        rendererModel = nextModel;
        syncRuntimeSheetOverlayModel();
        syncRuntimeSessionHostState();
        if (syncRuntimeSessionActiveCellIntoView({
          notifyViewportChange: false,
        })) {
          nextModel = createNextModel();
          rendererModel = nextModel;
          syncRuntimeSheetOverlayModel();
        }
        syncRuntimeDefaultInteractionSystem();
        requestRendererModelNotification();
        if (notifySheetOverlay) {
          requestSheetOverlayModelNotification();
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
          recomputeRuntimeAutoExpandedRowHeights();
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

  function createRuntimeRendererInputFromSession<
    TReadModel extends CanvasCellSourceReadModel,
    TReadContext,
    TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
    TSort = unknown,
    TFilterMenu = unknown,
    TContextMenuKind = unknown,
    TContextMenuModel = unknown,
  >(
    binding: GridRuntimeSessionBinding<
      TReadModel,
      TReadContext,
      TContextMenuKind,
      TContextMenuModel
    >,
    input: GridRuntimeSessionFrameInput,
  ): GridRendererRuntimeInput<
    TReadModel,
    TReadContext,
    TFilterTarget,
    TSort,
    TFilterMenu,
    TContextMenuKind,
    TContextMenuModel
  > {
    const layout = resolveGridRuntimeSessionLayout({
      layout: input.layout,
      session: binding.session,
    });
    const windowState = syncWindowState(
      createGridRendererWindowStateInputFromSession(binding.session, {
        chrome: input.chrome,
        cols: runtimeGridSize.cols,
        layout,
        onViewportChange: () => refreshRendererModel?.(),
        overscan: input.overscan,
        rows: runtimeGridSize.rows,
      }),
    );

    return createRuntimeRendererInput({
      contextMenu: binding.contextMenu,
      input: createGridRendererInputFromSession<
        TReadModel,
        TReadContext,
        TFilterTarget,
        TSort,
        TFilterMenu
      >(binding.session, {
        gridWindow: windowState.model,
        layout,
      }),
      paintCacheKey: input.paintCacheKey,
    });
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

  function resolveGridRuntimeSessionLayout<
    TReadModel extends CanvasCellSourceReadModel,
    TReadContext,
  >(
    input: Pick<
      GridRuntimeSessionBinding<TReadModel, TReadContext>
        & GridRuntimeSessionFrameInput,
      "layout" | "session"
    >,
  ): GridLayoutMetrics {
    if (input.layout) {
      runtimeSessionLayoutCache = null;
      return input.layout;
    }

    const key = createGridRendererLayoutKeyFromSession(input.session);
    if (runtimeSessionLayoutCache?.key === key) {
      return runtimeSessionLayoutCache.layout;
    }

    const layout = createGridRendererLayoutFromSession(input.session);
    runtimeSessionLayoutCache = {
      key,
      layout,
    };
    return layout;
  }

  function syncRuntimeSessionInvalidationSubscription(
    source: GridRendererInvalidationSource | null,
  ): void {
    if (runtimeSessionInvalidationSource === source) return;

    detachRuntimeSessionInvalidationSubscription();
    runtimeSessionInvalidationSource = source;
    detachRuntimeSessionInvalidation =
      source?.subscribeRendererInvalidation(
        refreshRuntimeRendererModelFromSession,
      ) ?? null;
  }

  function detachRuntimeSessionInvalidationSubscription(): void {
    detachRuntimeSessionInvalidation?.();
    detachRuntimeSessionInvalidation = null;
    runtimeSessionInvalidationSource = null;
  }

  function refreshRuntimeRendererModelFromSession(): void {
    if (status === "disposed") return;

    refreshRendererModel?.();
    flushRendererModelNotification();
    flushSheetOverlayModelNotification();
    flushScheduledRepaint();
  }

  function createRuntimeGridPointHost(viewport: GridVirtualScrollViewport) {
    return createGridVirtualScrollPointHost(
      getGridClientRectHost(rootElement),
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
      rootRect: getGridResizeOverlayRootRect(rootElement),
    });
    runtimeSheetOverlayModel = previewModel
      ? {
          ...baseModel,
          resizePreview: previewModel,
        }
      : baseModel;
  }

  function requestRendererModelNotification(): void {
    if (
      status === "disposed"
      || rendererModelNotificationQueued
      || rendererModelListeners.size === 0
    ) {
      return;
    }

    rendererModelNotificationQueued = true;
    scheduleMicrotask(() => {
      if (!rendererModelNotificationQueued) return;
      rendererModelNotificationQueued = false;
      if (status === "disposed") return;

      notifyRendererModelListeners();
    });
  }

  function flushRendererModelNotification(): void {
    if (!rendererModelNotificationQueued) return;

    rendererModelNotificationQueued = false;
    notifyRendererModelListeners();
  }

  function notifyRendererModelListeners(): void {
    if (status === "disposed") return;

    for (const listener of Array.from(rendererModelListeners)) {
      listener();
    }
  }

  function requestSheetOverlayModelNotification(): void {
    if (
      status === "disposed"
      || sheetOverlayModelNotificationQueued
      || sheetOverlayModelListeners.size === 0
    ) {
      return;
    }

    sheetOverlayModelNotificationQueued = true;
    scheduleMicrotask(() => {
      sheetOverlayModelNotificationQueued = false;
      if (status === "disposed") return;

      notifySheetOverlayModelListeners();
    });
  }

  function flushSheetOverlayModelNotification(): void {
    if (!sheetOverlayModelNotificationQueued) return;

    sheetOverlayModelNotificationQueued = false;
    notifySheetOverlayModelListeners();
  }

  function notifySheetOverlayModelListeners(): void {
    if (status === "disposed") return;

    for (const listener of Array.from(sheetOverlayModelListeners)) {
      listener();
    }
  }

  function scheduleAutoExpandedRowHeightsRecompute(): void {
    if (status === "disposed") {
      return;
    }
    if (isRuntimeAutoExpandedRowHeightsRecomputeBlocked()) {
      autoExpandedRowHeightsRecomputeDirty = true;
      return;
    }
    if (scheduledAutoExpandedRowHeightsCancel) {
      autoExpandedRowHeightsRecomputeDirty = true;
      return;
    }

    const run = () => {
      scheduledAutoExpandedRowHeightsCancel = null;
      if (isRuntimeAutoExpandedRowHeightsRecomputeBlocked()) {
        autoExpandedRowHeightsRecomputeDirty = true;
        return;
      }
      autoExpandedRowHeightsRecomputeDirty = false;
      recomputeRuntimeAutoExpandedRowHeights();
      if (!autoExpandedRowHeightsRecomputeDirty) return;

      autoExpandedRowHeightsRecomputeDirty = false;
      scheduleAutoExpandedRowHeightsRecompute();
    };

    if (scheduleRepaint) {
      scheduledAutoExpandedRowHeightsCancel = scheduleRepaint(run);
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

  function isRuntimeAutoExpandedRowHeightsRecomputeBlocked(): boolean {
    return rendererSession?.getState().editingCell != null;
  }

  function recomputeRuntimeAutoExpandedRowHeights(): boolean {
    if (!rendererSession || !rendererModel) return false;

    const measurementHost = getRuntimeResizeMeasurementHost();
    if (!measurementHost) return false;

    const layout = createGridRendererLayoutFromSession(rendererSession);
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

  function requestRepaint(): boolean {
    if (!canvasSurfaceController || !rendererModel) return false;
    repaintRequested = true;
    if (scheduledRepaintCancel) return true;

    if (!scheduleRepaint) {
      return flushScheduledRepaint();
    }

    scheduledRepaintCancel = scheduleRepaint(() => {
      scheduledRepaintCancel = null;
      flushScheduledRepaint();
    });
    return true;
  }

  function flushScheduledRepaint(): boolean {
    if (scheduledRepaintCancel) {
      const cancel = scheduledRepaintCancel;
      scheduledRepaintCancel = null;
      cancel();
    }

    if (!repaintRequested) return false;
    repaintRequested = false;
    return repaint();
  }

  function repaint(): boolean {
    if (!canvasSurfaceController || !rendererModel) return false;

    const model = rendererModel.viewportCanvasModel;
    canvasSurfaceController.paint({
      model: createScrollbarOverlayPaintModel(model),
      paintCacheKey: model.paintCacheKey,
    });
    return true;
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
      getRootCursorTarget(rootElement),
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
      ?? getRootCursorTarget(rootElement)
      ?? getCanvasEventTarget(canvasElement);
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
        layout: rendererModel.frameModel.layout,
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
    getRootFocusTarget(rootElement)?.focus();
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
        ?? (rootElement as GridRuntimeActiveElementHost | null)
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
      chrome: input.chrome,
      freeze: input.freeze,
      layout: input.layout,
    };
    runtimeWindowController = createGridWindowRuntimeController({
      chrome: input.chrome,
      freeze: input.freeze,
      getViewportState: getRuntimeViewportState,
      layout: input.layout,
      updateViewportState: updateRuntimeViewportState,
    });
    runtimeWindowControllerRevision += 1;

    return runtimeWindowController;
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

    const target = getCanvasEventTarget(canvasElement);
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
    const rootTarget = getRootEventTarget(rootElement);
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

    const rootTarget = getRootEventTarget(rootElement);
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
    const rootTarget = getRootEventTarget(rootElement);
    if (rootTarget) {
      const wheelListener: GridRuntimeEventListener = (event) => {
        if (!shouldHandleRootEvent(event)) return;
        controller.onWheel(event as GridRootWheelInteractionEvent);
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
    attachViewportSizeController({
      controller: rootElement
        ? runtimeWindowController?.rootViewportController ?? null
        : null,
      force,
    });
  }

  function bindViewportSizeListeners({
    measure = true,
  }: {
    measure?: boolean;
  } = {}): void {
    detachViewportSizeListeners?.();
    detachViewportSizeListeners = null;

    const controller = viewportSizeController;
    if (!controller) return;

    if (measure) {
      applyMeasuredViewportSize(controller);
    }

    const windowTarget = getGlobalEventTarget?.("window");
    if (!windowTarget) return;

    const resizeListener: GridRuntimeEventListener = () => {
      applyMeasuredViewportSize(controller);
    };
    windowTarget.addEventListener("resize", resizeListener);
    detachViewportSizeListeners = () => {
      windowTarget.removeEventListener("resize", resizeListener);
    };
  }

  function applyMeasuredViewportSize(
    controller: GridRuntimeViewportSizeController,
    {
      notify = true,
    }: {
      notify?: boolean;
    } = {},
  ): void {
    const size = measureViewportSize();
    if (!size) return;

    if (notify) {
      controller.applySize(size);
      return;
    }

    runWithRuntimeViewportChangeListenerSuppressed(() => {
      controller.applySize(size);
    });
  }

  function runWithRuntimeViewportChangeListenerSuppressed<T>(
    run: () => T,
  ): T {
    const previous = runtimeViewportChangeListenerSuppressed;
    runtimeViewportChangeListenerSuppressed = true;
    try {
      return run();
    } finally {
      runtimeViewportChangeListenerSuppressed = previous;
    }
  }

  function measureViewportSize(): GridViewportSizeSnapshot | null {
    const host = getViewportMeasurementHost(rootElement);
    if (!host) return null;

    const rect = host.getBoundingClientRect();
    return {
      height: rect.height,
      width: rect.width,
    };
  }

  function shouldHandleRootEvent(event: unknown): boolean {
    if (isEventPropagationStopped(event)) return false;
    return shouldHandleRootInteractionEvent?.(event) ?? true;
  }

  function cancelScheduledRepaint(): void {
    scheduledRepaintCancel?.();
    scheduledRepaintCancel = null;
    repaintRequested = false;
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
    const target = getCanvasEventTarget(canvasElement);
    if (target?.style) {
      target.style.cursor = "";
    }
  }

  function clearRootHeaderCursor(): void {
    const target = getRootCursorTarget(rootElement);
    if (target?.style) {
      target.style.cursor = "";
    }
  }

  function syncRootHeaderCursor(): void {
    const target = getRootCursorTarget(rootElement);
    if (target?.style) {
      target.style.cursor = runtimeHeaderCursor ?? "";
    }
  }

  function syncCanvasSurfaceCursor(): void {
    const target = getCanvasEventTarget(canvasElement);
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
  const host = getViewportMeasurementHost(element);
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
  return key.chrome === input.chrome
    && key.layout === input.layout
    && isSameRuntimeWindowFreeze(key.freeze, input.freeze);
}

function isSameRuntimeViewportState(
  a: GridViewportState,
  b: GridViewportState,
): boolean {
  return a.height === b.height
    && a.scrollLeft === b.scrollLeft
    && a.scrollTop === b.scrollTop
    && a.width === b.width;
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

function getViewportMeasurementHost(
  element: unknown,
): GridRuntimeViewportMeasurementHost | null {
  const candidate =
    element as Partial<GridRuntimeViewportMeasurementHost> | null;
  if (
    !candidate
    || typeof candidate.getBoundingClientRect !== "function"
  ) {
    return null;
  }

  return candidate as GridRuntimeViewportMeasurementHost;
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

function getDefaultViewportFallbackSize(): GridViewportSizeSnapshot {
  return {
    height: 0,
    width: 0,
  };
}

function getGridSizeFromLayout(
  layout: GridLayoutMetrics,
): { rows: number; cols: number } {
  return {
    cols: Math.max(0, layout.columnBoundaries.length - 1),
    rows: Math.max(0, layout.rowBoundaries.length - 1),
  };
}

function resolveGridRuntimeSessionGridSize(
  input: {
    cols?: number;
    rows?: number;
    session: GridRendererSession;
  },
): { rows: number; cols: number } {
  const gridSize = getGridRendererGridSizeFromSession(input.session);

  return {
    cols: input.cols ?? gridSize.cols,
    rows: input.rows ?? gridSize.rows,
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
