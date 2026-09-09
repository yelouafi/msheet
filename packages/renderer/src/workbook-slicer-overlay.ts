import {createWorkbookObjectResizeHandles} from "./workbook-object-resize-handles";
import type {GridLayoutMetrics} from "@msheet/grid-layout";
import {getWorkbookTimelineReadModel, getWorkbookSlicerEditorReadModel, getWorkbookSlicerReadModel, type WorkbookSessionSnapshot} from "@msheet/session/runtime";
import type {GridRenderTransaction} from "./transaction";
import type {GridRootScrollbarModel} from "./grid-root-scrollbar-model";
import {createWorkbookObjectOverlayHost, placeWorkbookObject} from "./workbook-object-overlay-placement";

/** Resolve member data only for objects visible in the current pane layout. */
export function createWorkbookSlicerOverlays(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics,
  transaction: GridRenderTransaction, scrollbars: GridRootScrollbarModel, zoom = 1) {
  const host = createWorkbookObjectOverlayHost(snapshot.workbook.revision, transaction, scrollbars, zoom);
  let source: ReturnType<typeof snapshot.workbook.objects>;
  try {source = snapshot.workbook.objects(snapshot.activeSheetId);}
  catch (error) {return {...host, objects: [], readError: error instanceof Error ? error.message : String(error)};}
  const objects = source.flatMap((object, objectIndex) => {
    if (object.kind !== "slicer") return [];
    const placement = placeWorkbookObject(object.anchor, layout, transaction, host.clipRect, zoom);
    if (!placement) return [];
    let readModel: ReturnType<typeof getWorkbookSlicerReadModel> = null, readError: string | null = null;
    let timeline: ReturnType<typeof getWorkbookTimelineReadModel> = null;
    let editor: ReturnType<typeof getWorkbookSlicerEditorReadModel> = null;
    try {editor = getWorkbookSlicerEditorReadModel(snapshot, object.id); readModel = getWorkbookSlicerReadModel(snapshot, object.id); timeline = getWorkbookTimelineReadModel(snapshot, object.id);}
    catch (error) {readError = error instanceof Error ? error.message : String(error);}
    return [{id: object.id, name: object.name, zIndex: objectIndex + 1, ...placement,
      handles: createWorkbookObjectResizeHandles(placement.rect),
      selected: snapshot.selectedSheetObjectId === object.id, interactive: !snapshot.editing, readModel, readError,
      timeline, anchorTarget: editor?.anchorTarget ?? null, deleteCommand: editor?.deleteCommand ?? null, members: readModel?.members ?? []}];
  });
  return {...host, objects, readError: null};
}
export type WorkbookSlicerOverlayViewModel = ReturnType<typeof createWorkbookSlicerOverlays>;
