import type { RectBounds } from "@msheet/core/bounds";
import type { CellWrapStyle } from "@msheet/core/types";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import type { SpreadsheetInteractionController } from "@msheet/interaction";
import type {
  GridContextMenuKind,
  GridContextMenuModel,
  SpreadsheetSession,
} from "@msheet/session";
import {
  createGridRuntime as createRendererGridRuntime,
  type GridRuntimeOptions as RendererGridRuntimeOptions,
  type GridRuntimeSessionBinding as RendererGridRuntimeSessionBinding,
} from "./grid-runtime";
import {
  getCanvasOverflowTextClipRectForReader,
  type CanvasOverflowTextClipRectForReaderInput,
} from "./sheet-canvas-overflow-clip";
import type { GridRendererRuntimeModel } from "./grid-renderer-runtime";
import type { GridFilterHeaderTarget } from "./filter-header-overlay-view-model";
import type { GridSheetOverlayViewModel } from "./grid-sheet-overlay-view-model";

export type {
  GridRuntimeContextMenuState,
} from "./grid-runtime";

export type GridRuntimeRendererModel<
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
  TFilterMenu = unknown,
  TContextMenuKind = unknown,
  TContextMenuModel = unknown,
> = GridRendererRuntimeModel<
  TFilterTarget,
  TSort,
  TFilterMenu,
  TContextMenuKind,
  TContextMenuModel
>;

export type GridRuntimeSheetOverlayModel<
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
  TFilterMenu = unknown,
> = GridSheetOverlayViewModel<TFilterTarget, TSort, TFilterMenu>;

export type GridRuntimeGlobalEventTargetName = "document" | "window";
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

export type GridRuntimeGlobalEventTargetProvider = (
  target: GridRuntimeGlobalEventTargetName,
) => GridRuntimeEventTarget | null;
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

export interface GridRuntimeViewportSizeSnapshot {
  width: number;
  height: number;
}

export interface GridRuntimeOptions {
  getGlobalEventTarget?: GridRuntimeGlobalEventTargetProvider;
  getPixelRatio?: () => number;
  getViewportFallbackSize?: () => GridRuntimeViewportSizeSnapshot;
  scheduleScrollbarOverlayHide?: GridRuntimeTimeoutScheduler;
  scheduleRepaint?: GridRuntimeRepaintScheduler;
  scrollbarOverlayVisibleMs?: number;
  shouldHandleRootInteractionEvent?: (event: unknown) => boolean;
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

export type GridRuntimeModelListener = () => void;

export interface GridRuntimeInvalidationSource {
  subscribeRendererInvalidation: (
    listener: GridRuntimeModelListener,
  ) => () => void;
}

export type GridRuntimeInteractionController = Pick<
  SpreadsheetInteractionController,
  | "focusEditor"
  | "focusGrid"
  | "handleGridKey"
  | "pointerDownOnCell"
  | "pointerMoveToCell"
  | "pointerUp"
>;

export interface GridRuntimeContextMenuSession<
  TContextMenuKind = GridContextMenuKind,
  TContextMenuModel = GridContextMenuModel,
> {
  gridContextMenu: {
    getModel: (kind: TContextMenuKind) => TContextMenuModel;
  };
}

export interface GridRuntimeSessionBinding<
  TContextMenuKind = GridContextMenuKind,
  TContextMenuModel = GridContextMenuModel,
> {
  contextMenu?: {
    session: GridRuntimeContextMenuSession<
      TContextMenuKind,
      TContextMenuModel
    >;
  };
  interaction: GridRuntimeInteractionController;
  invalidation: GridRuntimeInvalidationSource;
  session: SpreadsheetSession;
}

export interface GridRuntimeSessionFrameInput {
  paintCacheKey?: unknown;
}

export interface GridRuntime<
  TRootElement = unknown,
  TCanvasElement = unknown,
  TOverlayHostElement = unknown,
> {
  attachCanvasElement: (element: TCanvasElement | null) => void;
  attachRootElement: (element: TRootElement | null) => void;
  closeContextMenu: () => boolean;
  dispose: () => void;
  getRendererModel: () => GridRuntimeRendererModel | null;
  getSheetOverlayModel: () => GridRuntimeSheetOverlayModel | null;
  mount: (
    input?: GridRuntimeMountInput<
      TRootElement,
      TCanvasElement,
      TOverlayHostElement
    >,
  ) => void;
  subscribeRendererModel: (
    listener: GridRuntimeModelListener,
  ) => () => void;
  subscribeSheetOverlayModel: (
    listener: GridRuntimeModelListener,
  ) => () => void;
  bindSessionRuntime: (input: GridRuntimeSessionBinding) => void;
  updateSessionFrame: <
    TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
    TSort = unknown,
    TFilterMenu = unknown,
    TContextMenuKind = GridContextMenuKind,
    TContextMenuModel = GridContextMenuModel,
  >(
    input?: GridRuntimeSessionFrameInput,
  ) => GridRuntimeRendererModel<
    TFilterTarget,
    TSort,
    TFilterMenu,
    TContextMenuKind,
    TContextMenuModel
  >;
}

export function createGridRuntime<
  TRootElement = unknown,
  TCanvasElement = unknown,
  TOverlayHostElement = unknown,
>(
  options: GridRuntimeOptions = {},
): GridRuntime<
  TRootElement,
  TCanvasElement,
  TOverlayHostElement
> {
  const runtime = createRendererGridRuntime<
    TRootElement,
    any,
    TOverlayHostElement,
    any,
    any,
    any,
    any,
    any,
    any,
    any
  >(options as RendererGridRuntimeOptions);

  return {
    attachCanvasElement: (element) => runtime.attachCanvasElement(element as any),
    attachRootElement: runtime.attachRootElement,
    closeContextMenu: runtime.closeContextMenu,
    dispose: runtime.dispose,
    getRendererModel: runtime.getRendererModel,
    getSheetOverlayModel: runtime.getSheetOverlayModel,
    mount: (input) => runtime.mount(input as any),
    subscribeRendererModel: runtime.subscribeRendererModel,
    subscribeSheetOverlayModel: runtime.subscribeSheetOverlayModel,
    bindSessionRuntime: (input) => {
      runtime.bindSessionRuntime(
        input as RendererGridRuntimeSessionBinding<any, any, any, any>,
      );
    },
    updateSessionFrame: (input) =>
      runtime.updateSessionFrame(input as any) as any,
  };
}

export interface GridOverflowTextClipRect {
  left: number;
  width: number;
}

export type GridOverflowTextAlign = "left" | "center" | "right";

export interface GridOverflowTextClipRectForReaderInput<TReadModel> {
  bounds: RectBounds;
  layout: GridLayoutMetrics;
  rect: GridOverflowTextClipRect;
  resolveCellBackgroundColor: (model: TReadModel) => string | null;
  resolveCellDataBar?: (model: TReadModel) => unknown;
  resolveCellDisplayText: (model: TReadModel) => string;
  resolveCellIsBlank: (model: TReadModel) => boolean;
  resolveCellIsMerged: (model: TReadModel) => boolean;
  resolveCellReadModel: (row: number, col: number) => TReadModel;
  textAlign: GridOverflowTextAlign;
  wrapStyle: CellWrapStyle;
}

export function getGridOverflowTextClipRectForReader<TReadModel>(
  input: GridOverflowTextClipRectForReaderInput<TReadModel>,
): GridOverflowTextClipRect {
  return getCanvasOverflowTextClipRectForReader(
    input as CanvasOverflowTextClipRectForReaderInput<TReadModel>,
  );
}

export {
  createGridRendererLayoutMetrics,
  type GridRendererSessionLayoutSheet,
} from "./grid-renderer-session";

export {
  type GridRendererRuntimeModel,
} from "./grid-renderer-runtime";

export {
  type GridInteractionLayerHostModel,
  type GridRootElementHostModel,
} from "./grid-root-host";

export {
  type GridRootInteractionController,
  type GridRootScrollController,
  type GridRootScrollSnapshot,
  type GridRootSurfaceElementController,
} from "./grid-root-interaction-controller";

export {
  type GridRootInteractionSystem,
  type GridRootWindowDragController,
} from "./grid-root-interaction-system";

export {
  type GridRootScrollInteractionController,
} from "./grid-root-scroll-interaction-controller";

export {
  type GridViewportCanvasModel,
} from "./grid-viewport-canvas";

export {
  type GridCellEditorOverlayViewModel,
  type GridCellEditorTextStyle,
  getGridCellEditorVerticalInsets,
} from "./cell-editor-overlay-view-model";

export {
  type GridContextMenuAnchorPoint,
  type GridContextMenuViewModel,
} from "./grid-context-menu-view-model";

export {
  type GridFilterHeaderButtonViewModel,
  type GridFilterHeaderMenuAnchorViewModel,
  type GridFilterHeaderTarget,
} from "./filter-header-overlay-view-model";

export {
  type GridResizeOverlayViewModel,
} from "./grid-resize-overlay-view-model";

export {
  type GridTableTotalRowOverlayViewModel,
} from "./table-total-row-overlay-view-model";

export {
  GRID_ROOT_SCROLLBAR_THUMB_COLOR,
} from "./grid-root-scrollbar-canvas";

export {
  TABLE_ACTIVE_BORDER,
  TABLE_BANDED_COLUMN_FILL,
  TABLE_BANDED_ROW_FILL,
  TABLE_EMPHASIZED_COLUMN_FILL,
  TABLE_HEADER_FILL,
  TABLE_HEADER_TEXT,
  TABLE_TOTAL_ROW_FILL,
  TABLE_TOTAL_ROW_SEPARATOR,
} from "./sheet-canvas-types";

export {
  DEFAULT_GRID_RENDER_SURFACE_CHROME,
} from "./transaction";
