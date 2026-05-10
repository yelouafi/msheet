import {
  getGridOverlayViewportRect,
  getSheetPointFromGridPoint,
} from "./grid-hit-testing";
import { createGridInteractionFrameModel } from "./grid-interaction-hit-testing";
import {
  createSheetOverlayButtonModel,
  createSheetOverlayDropdownModel,
  getOverlayPaneLocalPosition,
  getOverlayPaneLocalRect,
  getOverlayPaneStickyAxes,
} from "./overlay-commands";
import {
  buildGridRenderTransaction,
  getSheetOverlayRenderGeometry,
  getSheetPointFromSurfacePoint,
} from "./transaction";

export interface GridRenderController {
  buildRenderTransaction: typeof buildGridRenderTransaction;
  createInteractionFrame: typeof createGridInteractionFrameModel;
  createSheetOverlayButtonModel: typeof createSheetOverlayButtonModel;
  createSheetOverlayDropdownModel: typeof createSheetOverlayDropdownModel;
  getGridOverlayViewportRect: typeof getGridOverlayViewportRect;
  getOverlayPaneLocalPosition: typeof getOverlayPaneLocalPosition;
  getOverlayPaneLocalRect: typeof getOverlayPaneLocalRect;
  getOverlayPaneStickyAxes: typeof getOverlayPaneStickyAxes;
  getSheetOverlayRenderGeometry: typeof getSheetOverlayRenderGeometry;
  getSheetPointFromGridPoint: typeof getSheetPointFromGridPoint;
  getSheetPointFromSurfacePoint: typeof getSheetPointFromSurfacePoint;
}

export function createGridRenderController(): GridRenderController {
  return {
    buildRenderTransaction: buildGridRenderTransaction,
    createInteractionFrame: createGridInteractionFrameModel,
    createSheetOverlayButtonModel,
    createSheetOverlayDropdownModel,
    getGridOverlayViewportRect,
    getOverlayPaneLocalPosition,
    getOverlayPaneLocalRect,
    getOverlayPaneStickyAxes,
    getSheetOverlayRenderGeometry,
    getSheetPointFromGridPoint,
    getSheetPointFromSurfacePoint,
  };
}
