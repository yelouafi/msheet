import {type GridLayoutMetrics} from "@msheet/grid-layout";
import {getWorkbookImageReadModel, type WorkbookSessionSnapshot} from "@msheet/session/runtime";
import {createWorkbookObjectOverlayHost, placeWorkbookObject} from "./workbook-object-overlay-placement";
import type {GridRenderTransaction} from "./transaction";
import type {GridRootScrollbarModel} from "./grid-root-scrollbar-model";
import {createWorkbookObjectResizeHandles} from "./workbook-object-resize-handles";

/** Use shared pane placement and global object stacking for embedded images. */
export function createWorkbookImageOverlays(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics,
  transaction: GridRenderTransaction, scrollbars: GridRootScrollbarModel, zoom = 1) {
  const {gestureKey, clipRect} = createWorkbookObjectOverlayHost(snapshot.workbook.revision, transaction, scrollbars, zoom);
  let source: ReturnType<typeof snapshot.workbook.objects>;
  try {source = snapshot.workbook.objects(snapshot.activeSheetId);}
  catch (error) {return {gestureKey, clipRect, objects: [], readError: error instanceof Error ? error.message : String(error)};}
  const objects = source.flatMap((object, objectIndex) => {
    if (object.kind !== "image") return [];
    const placement = placeWorkbookObject(object.anchor, layout, transaction, clipRect, zoom);
    if (!placement) return [];
    const {rect, sheetRect} = placement;
    const read = getWorkbookImageReadModel(snapshot, object.id)!;
    const handles = createWorkbookObjectResizeHandles(rect);
    return [{id: object.id, name: object.name, rect, sheetRect, handles, zIndex: objectIndex + 1, image: read.object.image,
      interactive: !snapshot.editing, selected: snapshot.selectedSheetObjectId === object.id, deleteCommand: read.deleteCommand}];
  });
  return {gestureKey, clipRect, objects, readError: null};
}
export type WorkbookImageOverlayViewModel = ReturnType<typeof createWorkbookImageOverlays>;
