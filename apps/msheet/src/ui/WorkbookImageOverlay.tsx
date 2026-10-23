import {resolveWorkbookImageDrag} from "./spreadsheet-ui-renderer";
import type {ComponentProps} from "react";
import {SheetObjectFrame} from "./controls/SheetObjectFrame";
import type {WorkbookImageOverlayViewModel} from "./spreadsheet-ui-renderer";

type Model = WorkbookImageOverlayViewModel;
export function WorkbookImageOverlay({model, frame, applyAnchor, selectObject, deleteObject, returnFocusToGrid}: {
  frame: Parameters<typeof resolveWorkbookImageDrag>[0];
  applyAnchor: (command: NonNullable<ReturnType<typeof resolveWorkbookImageDrag>>["command"]) => Promise<void>;
  model: Model;
  selectObject: (objectId: string | null) => void;
  deleteObject: (command: NonNullable<Model["objects"][number]["deleteCommand"]>) => void;
  returnFocusToGrid: () => void;
}) {
  return <div style={{...model.clipRect, position: "absolute", overflow: "hidden", pointerEvents: "none"}}>
    {model.readError ? <p role="alert" className="absolute right-2 top-2 rounded border border-danger/30 bg-surface p-2 text-xs text-danger">{model.readError}</p> : null}
    {model.objects.map(object => <ImageObject key={object.id} object={object}
      frame={frame} applyAnchor={applyAnchor} selectObject={selectObject} deleteObject={deleteObject} returnFocusToGrid={returnFocusToGrid} />)}
  </div>;
}

function ImageObject({object, frame, applyAnchor, selectObject, deleteObject, returnFocusToGrid}:
  Omit<ComponentProps<typeof WorkbookImageOverlay>, "model"> & {object: Model["objects"][number]}) {
  return <SheetObjectFrame object={object} frame={frame} gestureKey={frame.images.gestureKey} testId="workbook-image"
      resolveDrag={resolveWorkbookImageDrag} applyAnchor={applyAnchor} editable={!!object.deleteCommand} moveFrom="frame" focusOnSelect
      className="flex flex-col overflow-hidden border border-transparent" idleBorderClassName="border-transparent"
      selectObject={selectObject} returnFocusToGrid={returnFocusToGrid}
      onKeyDown={event => {
        if (event.key === "Delete" || event.key === "Backspace") {event.preventDefault(); if (object.deleteCommand) {deleteObject(object.deleteCommand); returnFocusToGrid();}}
      }}>{() =>
      <img src={`data:${object.image.contentType};base64,${object.image.data}`} alt={object.image.description ?? object.image.title ?? object.name}
        title={object.image.title} draggable={false} className="h-full w-full" style={{pointerEvents: "none"}} />}
    </SheetObjectFrame>;
}
