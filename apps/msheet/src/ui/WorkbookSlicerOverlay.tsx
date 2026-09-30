import {useMountedRef} from "./use-mounted-ref";
import {WorkbookObjectPointerController, type WorkbookObjectResizeHandle} from "@msheet/interaction";
import {resolveWorkbookSlicerDrag} from "./spreadsheet-ui-renderer";
import {useEffect, useRef, useState, type ComponentProps, type PointerEvent as ReactPointerEvent} from "react";
import type {WorkbookSlicerOverlayViewModel} from "./spreadsheet-ui-renderer";
import type {WorkbookSlicerSelectionCommand, WorkbookSlicerEditorCommand, WorkbookTimelineRangeCommand} from "./spreadsheet-ui-session";
import {resolveDisplayLanguage, type DisplayLanguageSetting} from "./display-language";
import {getUiMessage} from "./ui-messages";

export function WorkbookSlicerOverlay({model, ...props}: {
  frame: Parameters<typeof resolveWorkbookSlicerDrag>[0];
  applyAnchor(command: NonNullable<ReturnType<typeof resolveWorkbookSlicerDrag>>["command"]): Promise<void>;
  model: WorkbookSlicerOverlayViewModel;
  displayLanguage?: DisplayLanguageSetting;
  dispatchCommand(command: WorkbookSlicerSelectionCommand | WorkbookSlicerEditorCommand | WorkbookTimelineRangeCommand): void;
  selectObject(objectId: string | null): void;
  returnFocusToGrid(): void;
}) {
  return <div style={{...model.clipRect, position: "absolute", overflow: "hidden", pointerEvents: "none"}}>
    {model.readError ? <p role="alert">{model.readError}</p> : null}
    {model.objects.map(object => <SlicerObject key={object.id} object={object} {...props} />)}
  </div>;
}
function SlicerObject({object, frame, applyAnchor, displayLanguage, dispatchCommand, selectObject, returnFocusToGrid}:
  Omit<ComponentProps<typeof WorkbookSlicerOverlay>, "model"> & {object: WorkbookSlicerOverlayViewModel["objects"][number]}) {
  const language = resolveDisplayLanguage({displayLanguage});
  const root = useRef<HTMLDivElement>(null), controller = useRef(new WorkbookObjectPointerController());
  const captured = useRef<typeof frame | null>(null), active = useMountedRef(), busy = useRef(false);
  const [preview, setPreview] = useState<NonNullable<ReturnType<typeof resolveWorkbookSlicerDrag>> | null>(null);
  const cancel = (pointerId?: number) => {
    const cancelled = controller.current.cancel(pointerId);
    if (pointerId !== undefined && !cancelled) return;
    captured.current = null; setPreview(null);
  };
  useEffect(() => () => {controller.current.cancel();}, []);
  useEffect(() => {cancel();}, [frame.slicers.gestureKey, frame.sheetId]);
  useEffect(() => {if (!object.selected) cancel();}, [object.selected]);
  const input = (event: ReactPointerEvent) => ({pointerId: event.pointerId, x: event.clientX, y: event.clientY});
  const begin = (event: ReactPointerEvent, handle: WorkbookObjectResizeHandle | null) => {
    event.stopPropagation();
    if (event.button !== 0 || !object.interactive) return;
    selectObject(object.id); root.current?.focus();
    if (!object.anchorTarget || busy.current) return;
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
    const result = resolveWorkbookSlicerDrag(source, object.id, gesture); if (!result) return;
    busy.current = true;
    try {await applyAnchor(result.command);} finally {if (active.current) busy.current = false;}
  };
  return <div ref={root} tabIndex={object.interactive ? 0 : -1} role="group" aria-label={object.name}
      aria-busy={object.readModel?.isBusy ?? false}
      data-testid={`workbook-slicer-${object.id}`} data-selected={object.selected || undefined}
      style={{...(preview?.rect ?? object.rect), position: "absolute", zIndex: object.zIndex, pointerEvents: object.interactive ? "auto" : "none"}}
      className={`flex flex-col overflow-hidden rounded border bg-white shadow-sm ${object.selected ? "border-green-600 ring-1 ring-green-600" : "border-gray-300"}`}
      onPointerDown={event => {event.stopPropagation(); if (object.interactive) selectObject(object.id);}}
      onPointerMove={event => {const gesture = controller.current.move(input(event)); if (gesture && captured.current) setPreview(resolveWorkbookSlicerDrag(captured.current, object.id, gesture));}}
      onPointerUp={event => {event.stopPropagation(); void finish(event);}}
      onPointerCancel={event => cancel(event.pointerId)} onLostPointerCapture={event => cancel(event.pointerId)}
      onFocus={() => {if (object.interactive) selectObject(object.id);}}
      onKeyDown={event => {event.stopPropagation(); if (event.target === event.currentTarget && (event.key === "Delete" || event.key === "Backspace") && object.deleteCommand) {event.preventDefault(); dispatchCommand(object.deleteCommand); returnFocusToGrid();} if (event.key === "Escape") {cancel(); event.preventDefault(); selectObject(null); returnFocusToGrid();}}}>
      <div data-testid={`workbook-slicer-drag-${object.id}`} onPointerDown={event => begin(event, null)} className="flex cursor-move items-center justify-between gap-2 border-b bg-gray-50 px-3 py-2">
        <strong className="truncate text-xs">{object.readModel?.fieldName ?? object.name}</strong>
        <button type="button" className="rounded px-1 text-sm disabled:opacity-40"
          aria-label={getUiMessage(language, "slicer.clearFilter")} disabled={!object.readModel?.clearCommand || !object.readModel.selectionActive}
          onPointerDown={event => event.stopPropagation()} onClick={() => {const command = object.readModel?.clearCommand; if (command) dispatchCommand(command);}}>↺</button>
      </div>
      {object.readModel?.isBusy ? <p role="status" className="px-2 py-1 text-xs text-gray-600">{getUiMessage(language, "slicer.filtering")}</p> : null}
      {object.readModel?.lastError ? <p role="alert" className="px-2 py-1 text-xs text-red-700">{object.readModel.lastError.message}</p> : null}
      {object.timeline ? <div className="flex flex-1 flex-col gap-2 overflow-auto p-2">
        <select aria-label={getUiMessage(language, "timeline.level")} value={object.timeline.level} className="self-start rounded border border-gray-300 px-2 py-1 text-xs"
          disabled={!object.timeline.levelOptions.some(option => option.command)} onChange={event => {const command = object.timeline?.levelOptions.find(option => option.level === event.target.value)?.command; if (command) dispatchCommand(command);}}>
          {object.timeline.levelOptions.map(option => <option key={option.level} value={option.level}>{getUiMessage(language, `timeline.level.${option.level}`)}</option>)}
        </select>
        <div className="flex gap-1 overflow-auto py-2">{object.timeline.buckets.map(bucket => <button key={bucket.key} type="button"
          data-testid={`workbook-timeline-bucket-${bucket.key}`} aria-pressed={bucket.selected} disabled={!bucket.selectCommand}
          className={`shrink-0 rounded border px-3 py-2 text-xs ${bucket.selected ? "border-green-400 bg-green-50 text-green-900" : "border-gray-200 bg-white text-gray-600"}`}
          onClick={event => {const command = event.shiftKey ? bucket.extendCommand : bucket.selectCommand; if (command) dispatchCommand(command);}}>{bucket.label}</button>)}</div>
        <p className="text-xs text-gray-500">{getUiMessage(language, "timeline.rangeHint")}</p>
      </div> : <div className="flex flex-1 flex-col gap-1 overflow-auto p-2">
        {object.readError ? <p role="alert" className="text-xs text-red-700">{object.readError}</p> : !object.readModel ? <p role="status" className="text-xs text-gray-500">{getUiMessage(language, "slicer.unavailable")}</p> : object.members.map(member =>
          <button key={member.key} type="button" aria-pressed={member.selected} disabled={!member.selectCommand}
            className={`rounded border px-2 py-1 text-left text-xs disabled:opacity-40 ${member.selected ? "border-green-400 bg-green-50 text-green-900" : "border-gray-200 bg-white text-gray-600"}`}
            onClick={event => {const command = event.ctrlKey || event.metaKey ? member.toggleCommand : member.selectCommand; if (command) dispatchCommand(command);}}>
            {member.label ?? getUiMessage(language, "filterMenu.blanks")}
          </button>)}
      </div>}
      {object.readModel ? <p aria-live="polite" className="shrink-0 border-t px-2 py-1 text-xs text-gray-600" data-testid={`workbook-slicer-summary-${object.id}`}>
        {object.readModel.selectionActive ? getUiMessage(language, "slicer.filteredSummary", {selected: object.readModel.selectedCount, total: object.readModel.memberCount})
          : getUiMessage(language, "slicer.allItems")}
      </p> : null}
      {object.selected && object.interactive && object.anchorTarget ? (preview?.handles ?? object.handles).map(handle => <span key={handle.handle}
        data-testid={`workbook-slicer-resize-${object.id}-${handle.handle}`} aria-hidden="true"
        className="absolute border border-green-700 bg-white" style={{...handle.rect, cursor: handle.cursor}}
        onPointerDown={event => begin(event, handle.handle)} />) : null}
    </div>;
}
