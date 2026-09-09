import {WorkbookObjectPointerController, type WorkbookObjectResizeHandle} from "@msheet/interaction";
import {resolveWorkbookImageDrag} from "./spreadsheet-ui-renderer";
import {useEffect, useRef, useState, type ComponentProps, type PointerEvent as ReactPointerEvent} from "react";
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
    {model.readError ? <p role="alert" className="absolute right-2 top-2 rounded border border-red-200 bg-white p-2 text-xs text-red-700">{model.readError}</p> : null}
    {model.objects.map(object => <ImageObject key={object.id} object={object}
      frame={frame} applyAnchor={applyAnchor} selectObject={selectObject} deleteObject={deleteObject} returnFocusToGrid={returnFocusToGrid} />)}
  </div>;
}

function ImageObject({object, frame, applyAnchor, selectObject, deleteObject, returnFocusToGrid}:
  Omit<ComponentProps<typeof WorkbookImageOverlay>, "model"> & {object: Model["objects"][number]}) {
  const root = useRef<HTMLDivElement>(null), controller = useRef(new WorkbookObjectPointerController());
  const captured = useRef<typeof frame | null>(null), active = useRef(true), busy = useRef(false);
  const [preview, setPreview] = useState<NonNullable<ReturnType<typeof resolveWorkbookImageDrag>> | null>(null);
  const cancel = (pointerId?: number) => {
    const cancelled = controller.current.cancel(pointerId);
    if (pointerId !== undefined && !cancelled) return;
    captured.current = null; setPreview(null);
  };
  useEffect(() => {active.current = true; return () => {active.current = false; controller.current.cancel();};}, []);
  useEffect(() => {cancel();}, [frame.images.gestureKey, frame.sheetId]);
  useEffect(() => {if (!object.selected) cancel();}, [object.selected]);
  const input = (event: ReactPointerEvent) => ({pointerId: event.pointerId, x: event.clientX, y: event.clientY});
  const begin = (event: ReactPointerEvent, handle: WorkbookObjectResizeHandle | null) => {
    event.stopPropagation();
    if (event.button !== 0 || !object.interactive) return;
    selectObject(object.id); root.current?.focus();
    if (!object.deleteCommand || busy.current) return;
    event.preventDefault();
    if (controller.current.begin({...input(event), objectId: object.id, handle})) {
      captured.current = frame; root.current?.setPointerCapture?.(event.pointerId);
    }
  };
  const finish = async (event: ReactPointerEvent) => {
    const gesture = controller.current.finish(input(event));
    if (!gesture) return;
    const source = captured.current;
    captured.current = null; setPreview(null);
    if (root.current?.hasPointerCapture?.(event.pointerId)) root.current.releasePointerCapture(event.pointerId);
    if (!source || gesture.deltaX === 0 && gesture.deltaY === 0) return;
    const result = resolveWorkbookImageDrag(source, object.id, gesture); if (!result) return;
    busy.current = true;
    try {await applyAnchor(result.command);} finally {if (active.current) busy.current = false;}
  };
  useEffect(() => {if (object.selected && object.interactive) root.current?.focus();}, [object.selected, object.interactive]);
  return <div ref={root} tabIndex={object.interactive ? 0 : -1} role="group" aria-label={object.name}
      data-testid={`workbook-image-${object.id}`} data-selected={object.selected || undefined}
      style={{...(preview?.rect ?? object.rect), position: "absolute", pointerEvents: object.interactive ? "auto" : "none", zIndex: object.zIndex}}
      className={`flex flex-col overflow-hidden border border-transparent ${object.selected ? "border-green-600 ring-1 ring-green-600" : "border-transparent"}`}
      onPointerDown={event => begin(event, null)}
      onPointerMove={event => {const gesture = controller.current.move(input(event)); if (gesture && captured.current) setPreview(resolveWorkbookImageDrag(captured.current, object.id, gesture));}}
      onPointerUp={event => {event.stopPropagation(); void finish(event);}}
      onPointerCancel={event => cancel(event.pointerId)} onLostPointerCapture={event => cancel(event.pointerId)}
      onFocus={() => {if (object.interactive) selectObject(object.id);}}
      onKeyDown={event => {
        event.stopPropagation();
        if (event.key === "Escape") {cancel(); event.preventDefault(); selectObject(null); returnFocusToGrid();}
        if (event.key === "Delete" || event.key === "Backspace") {event.preventDefault(); if (object.deleteCommand) {deleteObject(object.deleteCommand); returnFocusToGrid();}}
      }}>
      <img src={`data:${object.image.contentType};base64,${object.image.data}`} alt={object.image.description ?? object.image.title ?? object.name}
        title={object.image.title} draggable={false} className="h-full w-full" style={{pointerEvents: "none"}} />
      {object.selected && object.interactive && object.deleteCommand ? (preview?.handles ?? object.handles).map(handle => <span key={handle.handle}
        data-testid={`workbook-image-resize-${object.id}-${handle.handle}`} aria-hidden="true"
        className="absolute border border-green-700 bg-white" style={{...handle.rect, cursor: handle.cursor}}
        onPointerDown={event => begin(event, handle.handle)} />) : null}
    </div>;
}
