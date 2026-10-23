import type {WorkbookOpenPivotChartReportCommand} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import {resolveWorkbookChartDrag} from "./spreadsheet-ui-renderer";
import type {ComponentProps} from "react";
import {SheetObjectFrame} from "./controls/SheetObjectFrame";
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
  return <SheetObjectFrame object={object} frame={frame} gestureKey={frame.charts.gestureKey} testId="workbook-chart"
      resolveDrag={resolveWorkbookChartDrag} applyAnchor={applyAnchor} editable={!!object.deleteCommand} moveFrom="frame" focusOnSelect
      className="flex flex-col overflow-hidden border bg-surface shadow-sm" idleBorderClassName="border-border-strong"
      selectObject={selectObject} returnFocusToGrid={returnFocusToGrid}
      onKeyDown={event => {
        if (event.key === "Delete" || event.key === "Backspace") {event.preventDefault(); if (object.deleteCommand) {deleteObject(object.deleteCommand); returnFocusToGrid();}}
      }}>{() => <>
      {object.readError ? <p role="alert" className="p-3 text-xs text-red-700">{object.readError}</p>
        : <ChartSheetObjectContentView object={object} displayLanguage={displayLanguage} />}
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
    </>}</SheetObjectFrame>;
}
