import type {WorkbookOpenPivotChartReportCommand} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import {WorkbookObjectPointerController, type WorkbookObjectResizeHandle} from "@msheet/interaction";
import {resolveWorkbookChartDrag} from "./spreadsheet-ui-renderer";
import {useEffect, useRef, useState, type ComponentProps, type PointerEvent as ReactPointerEvent} from "react";
import type {WorkbookChartOverlayViewModel} from "./spreadsheet-ui-renderer";
import type {DisplayLanguageSetting} from "./display-language";
import {ChartSheetObjectContentView} from "./ChartSheetObjectContentView";

type Model = WorkbookChartOverlayViewModel;
export function WorkbookChartOverlay({model, frame, applyAnchor, displayLanguage, selectObject, deleteObject, openPivotReport, returnFocusToGrid}: {
  frame: Parameters<typeof resolveWorkbookChartDrag>[0];
  applyAnchor: (command: NonNullable<ReturnType<typeof resolveWorkbookChartDrag>>["command"]) => Promise<void>;
  model: Model;
  openPivotReport(command: WorkbookOpenPivotChartReportCommand): void;
  displayLanguage?: DisplayLanguageSetting;
  selectObject: (objectId: string | null) => void;
  deleteObject: (command: NonNullable<Model["objects"][number]["deleteCommand"]>) => void;
  returnFocusToGrid: () => void;
}) {
  return <div style={{...model.clipRect, position: "absolute", overflow: "hidden", pointerEvents: "none"}}>
    {model.readError ? <p role="alert" className="absolute right-2 top-2 rounded border border-red-200 bg-white p-2 text-xs text-red-700">{model.readError}</p> : null}
    {model.objects.map(object => <ChartObject key={object.id} object={object} displayLanguage={displayLanguage}
      frame={frame} applyAnchor={applyAnchor} selectObject={selectObject} deleteObject={deleteObject} openPivotReport={openPivotReport} returnFocusToGrid={returnFocusToGrid} />)}
  </div>;
}

function ChartObject({object, frame, applyAnchor, displayLanguage, selectObject, deleteObject, openPivotReport, returnFocusToGrid}:
  Omit<ComponentProps<typeof WorkbookChartOverlay>, "model"> & {object: Model["objects"][number]}) {
  const {t} = getUiStrings(displayLanguage);
  const root = useRef<HTMLDivElement>(null), controller = useRef(new WorkbookObjectPointerController());
  const captured = useRef<typeof frame | null>(null), active = useRef(true), busy = useRef(false);
  const [preview, setPreview] = useState<NonNullable<ReturnType<typeof resolveWorkbookChartDrag>> | null>(null);
  const cancel = (pointerId?: number) => {
    const cancelled = controller.current.cancel(pointerId);
    if (pointerId !== undefined && !cancelled) return;
    captured.current = null; setPreview(null);
  };
  useEffect(() => {active.current = true; return () => {active.current = false; controller.current.cancel();};}, []);
  useEffect(() => {cancel();}, [frame.charts.gestureKey, frame.sheetId]);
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
    const result = resolveWorkbookChartDrag(source, object.id, gesture); if (!result) return;
    busy.current = true;
    try {await applyAnchor(result.command);} finally {if (active.current) busy.current = false;}
  };
  useEffect(() => {if (object.selected && object.interactive) root.current?.focus();}, [object.selected, object.interactive]);
  return <div ref={root} tabIndex={object.interactive ? 0 : -1} role="group" aria-label={object.name}
      data-testid={`workbook-chart-${object.id}`} data-selected={object.selected || undefined}
      style={{...(preview?.rect ?? object.rect), position: "absolute", pointerEvents: object.interactive ? "auto" : "none", zIndex: object.zIndex}}
      className={`flex flex-col overflow-hidden border bg-white shadow-sm ${object.selected ? "border-green-600 ring-1 ring-green-600" : "border-gray-300"}`}
      onPointerDown={event => begin(event, null)}
      onPointerMove={event => {const gesture = controller.current.move(input(event)); if (gesture && captured.current) setPreview(resolveWorkbookChartDrag(captured.current, object.id, gesture));}}
      onPointerUp={event => {event.stopPropagation(); void finish(event);}}
      onPointerCancel={event => cancel(event.pointerId)} onLostPointerCapture={event => cancel(event.pointerId)}
      onFocus={() => {if (object.interactive) selectObject(object.id);}}
      onKeyDown={event => {
        event.stopPropagation();
        if (event.key === "Escape") {cancel(); event.preventDefault(); selectObject(null); returnFocusToGrid();}
        if (event.key === "Delete" || event.key === "Backspace") {event.preventDefault(); if (object.deleteCommand) {deleteObject(object.deleteCommand); returnFocusToGrid();}}
      }}>
      {object.readError ? <p role="alert" className="p-3 text-xs text-red-700">{object.readError}</p>
        : <ChartSheetObjectContentView object={object} displayLanguage={displayLanguage} dispatchCommand={() => {}} />}
      {object.pivotFieldsError ? <p role="alert" className="p-2 text-xs text-red-700">{object.pivotFieldsError}</p> : null}
      {object.pivotFields ? <div role="toolbar" aria-label={t("pivotChart.editorTitle")} data-testid={`pivot-chart-fields-${object.id}`}
        className="flex h-8 shrink-0 items-center gap-1 overflow-x-auto border-t border-blue-100 bg-blue-50 px-1.5">
        {object.pivotFields.fields.map(field => <button key={field.id} type="button" disabled={!field.command}
          data-testid={`pivot-chart-field-${object.id}-${field.id}`} data-field-area={field.area}
          aria-label={t("pivotChart.openField", {label: field.label, name: object.pivotFields!.pivotTableName})}
          className={`shrink-0 rounded border px-2 py-1 text-[10px] disabled:opacity-40 ${field.isFiltered ? "border-blue-500 bg-blue-600 text-white" : "border-blue-200 bg-white text-blue-800"}`}
          onPointerDown={event => event.stopPropagation()} onClick={event => {event.stopPropagation(); if (field.command) openPivotReport(field.command);}}>
          {t(`pivotChart.field.${field.area}`)}: {field.label}</button>)}
      </div> : null}
      {object.selected && object.interactive && object.deleteCommand ? (preview?.handles ?? object.handles).map(handle => <span key={handle.handle}
        data-testid={`workbook-chart-resize-${object.id}-${handle.handle}`} aria-hidden="true"
        className="absolute border border-green-700 bg-white" style={{...handle.rect, cursor: handle.cursor}}
        onPointerDown={event => begin(event, handle.handle)} />) : null}
    </div>;
}
