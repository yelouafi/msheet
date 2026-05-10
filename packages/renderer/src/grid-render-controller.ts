import {
  getGridOverlayViewportRect,
  getSheetPointFromGridPoint,
} from "./grid-hit-testing";
import { createGridInteractionFrameModel } from "./grid-interaction-hit-testing";
import {
  buildGridRenderTransaction,
  getSheetOverlayRenderGeometry,
  getSheetPointFromSurfacePoint,
} from "./transaction";

export interface GridRenderController {
  buildRenderTransaction: typeof buildGridRenderTransaction;
  createInteractionFrame: typeof createGridInteractionFrameModel;
  getGridOverlayViewportRect: typeof getGridOverlayViewportRect;
  getSheetOverlayRenderGeometry: typeof getSheetOverlayRenderGeometry;
  getSheetPointFromGridPoint: typeof getSheetPointFromGridPoint;
  getSheetPointFromSurfacePoint: typeof getSheetPointFromSurfacePoint;
}

export function createGridRenderController(): GridRenderController {
  return {
    buildRenderTransaction: buildGridRenderTransaction,
    createInteractionFrame: createGridInteractionFrameModel,
    getGridOverlayViewportRect,
    getSheetOverlayRenderGeometry,
    getSheetPointFromGridPoint,
    getSheetPointFromSurfacePoint,
  };
}
