import {
  createBorderOverlayCommands,
  parseBorderOverlayState,
} from "./border-overlay";
import {
  getGridOverlayViewportRect,
  getSheetPointFromGridPoint,
} from "./grid-hit-testing";
import {
  createGridFrameSnapshot,
  createGridFrameSnapshotFromSections,
  createGridFrameSnapshotSourceFromSections,
} from "./grid-frame-snapshot";
import {
  createGridFrameModelsFromRendererSnapshot,
  createGridFrameModelsFromSections,
} from "./grid-frame-models";
import { createGridFrameModel } from "./grid-frame-model";
import {
  createGridInteractionFrameModel,
  createGridInteractionFrameModelFromSections,
} from "./grid-interaction-hit-testing";
import {
  createGridRootScrollContentSize,
  createGridRootScrollModel,
} from "./grid-root-scroll-model";
import { createGridRootScrollbarModel } from "./grid-root-scrollbar-model";
import { createGridRootScrollIntoViewController } from "./grid-root-scroll-into-view-controller";
import { createGridRootVirtualScrollController } from "./grid-root-virtual-scroll-controller";
import { createGridRootViewportController } from "./grid-root-viewport-controller";
import { createGridRootWheelScrollController } from "./grid-root-wheel-scroll-controller";
import { createGridWindowModel } from "./grid-window-model";
import { createGridRootHostModel } from "./grid-root-host";
import {
  createGridViewportCanvasModel,
  createGridViewportCanvasSurfaceController,
  paintGridViewportCanvasModel,
  paintGridViewportFrame,
} from "./grid-viewport-canvas";
import {
  createSheetOverlayButtonModel,
  createSheetOverlayDropdownModel,
  getOverlayPaneLocalPosition,
  getOverlayPaneLocalRect,
  getOverlayPaneStickyAxes,
} from "./overlay-commands";
import {
  createCanvasCellSourceProvider,
  createCanvasCellModelSource,
} from "./sheet-canvas-cell-model";
import { getCanvasCellWrapStyle } from "./sheet-canvas-cell-style";
import {
  getCanvasOverflowTextClipRect,
  getCanvasOverflowTextClipRectForReader,
} from "./sheet-canvas-overflow-clip";
import {
  buildGridRenderTransaction,
  getSheetOverlayRenderGeometry,
  getSheetPointFromSurfacePoint,
} from "./transaction";

export interface GridRenderController {
  buildRenderTransaction: typeof buildGridRenderTransaction;
  createBorderOverlayCommands: typeof createBorderOverlayCommands;
  createCanvasCellModelSource: typeof createCanvasCellModelSource;
  createCanvasCellSourceProvider: typeof createCanvasCellSourceProvider;
  createFrameModel: typeof createGridFrameModel;
  createFrameModelsFromRendererSnapshot: typeof createGridFrameModelsFromRendererSnapshot;
  createFrameModelsFromSections: typeof createGridFrameModelsFromSections;
  createFrameSnapshot: typeof createGridFrameSnapshot;
  createFrameSnapshotFromSections: typeof createGridFrameSnapshotFromSections;
  createFrameSnapshotSource: typeof createGridFrameSnapshotSourceFromSections;
  createInteractionFrame: typeof createGridInteractionFrameModel;
  createInteractionFrameFromSections: typeof createGridInteractionFrameModelFromSections;
  createRootHostModel: typeof createGridRootHostModel;
  createRootScrollContentSize: typeof createGridRootScrollContentSize;
  createRootScrollbarModel: typeof createGridRootScrollbarModel;
  createRootScrollIntoViewController: typeof createGridRootScrollIntoViewController;
  createRootScrollModel: typeof createGridRootScrollModel;
  createRootVirtualScrollController: typeof createGridRootVirtualScrollController;
  createRootViewportController: typeof createGridRootViewportController;
  createRootWheelScrollController: typeof createGridRootWheelScrollController;
  createViewportCanvasSurfaceController: typeof createGridViewportCanvasSurfaceController;
  createViewportCanvasModel: typeof createGridViewportCanvasModel;
  createWindowModel: typeof createGridWindowModel;
  createSheetOverlayButtonModel: typeof createSheetOverlayButtonModel;
  createSheetOverlayDropdownModel: typeof createSheetOverlayDropdownModel;
  getGridOverlayViewportRect: typeof getGridOverlayViewportRect;
  getOverlayPaneLocalPosition: typeof getOverlayPaneLocalPosition;
  getOverlayPaneLocalRect: typeof getOverlayPaneLocalRect;
  getOverlayPaneStickyAxes: typeof getOverlayPaneStickyAxes;
  getCanvasCellWrapStyle: typeof getCanvasCellWrapStyle;
  getCanvasOverflowTextClipRect: typeof getCanvasOverflowTextClipRect;
  getCanvasOverflowTextClipRectForReader: typeof getCanvasOverflowTextClipRectForReader;
  getSheetOverlayRenderGeometry: typeof getSheetOverlayRenderGeometry;
  getSheetPointFromGridPoint: typeof getSheetPointFromGridPoint;
  getSheetPointFromSurfacePoint: typeof getSheetPointFromSurfacePoint;
  paintGridViewportCanvasModel: typeof paintGridViewportCanvasModel;
  paintGridViewportFrame: typeof paintGridViewportFrame;
  parseBorderOverlayState: typeof parseBorderOverlayState;
}

export function createGridRenderController(): GridRenderController {
  return {
    buildRenderTransaction: buildGridRenderTransaction,
    createBorderOverlayCommands,
    createCanvasCellModelSource,
    createCanvasCellSourceProvider,
    createFrameModel: createGridFrameModel,
    createFrameModelsFromRendererSnapshot: createGridFrameModelsFromRendererSnapshot,
    createFrameModelsFromSections: createGridFrameModelsFromSections,
    createFrameSnapshot: createGridFrameSnapshot,
    createFrameSnapshotFromSections: createGridFrameSnapshotFromSections,
    createFrameSnapshotSource: createGridFrameSnapshotSourceFromSections,
    createInteractionFrame: createGridInteractionFrameModel,
    createInteractionFrameFromSections: createGridInteractionFrameModelFromSections,
    createRootHostModel: createGridRootHostModel,
    createRootScrollContentSize: createGridRootScrollContentSize,
    createRootScrollbarModel: createGridRootScrollbarModel,
    createRootScrollIntoViewController: createGridRootScrollIntoViewController,
    createRootScrollModel: createGridRootScrollModel,
    createRootVirtualScrollController: createGridRootVirtualScrollController,
    createRootViewportController: createGridRootViewportController,
    createRootWheelScrollController: createGridRootWheelScrollController,
    createViewportCanvasSurfaceController: createGridViewportCanvasSurfaceController,
    createViewportCanvasModel: createGridViewportCanvasModel,
    createWindowModel: createGridWindowModel,
    createSheetOverlayButtonModel,
    createSheetOverlayDropdownModel,
    getGridOverlayViewportRect,
    getOverlayPaneLocalPosition,
    getOverlayPaneLocalRect,
    getOverlayPaneStickyAxes,
    getCanvasCellWrapStyle,
    getCanvasOverflowTextClipRect,
    getCanvasOverflowTextClipRectForReader,
    getSheetOverlayRenderGeometry,
    getSheetPointFromGridPoint,
    getSheetPointFromSurfacePoint,
    paintGridViewportCanvasModel,
    paintGridViewportFrame,
    parseBorderOverlayState,
  };
}
