import {createChartPointRenderViewModel} from "@msheet/charts";
import {type GridLayoutMetrics} from "@msheet/grid-layout";
import {formatCellValue, getWorkbookChartReadModel, getWorkbookPivotChartFieldsReadModel, type WorkbookSessionSnapshot} from "@msheet/session/runtime";
import {createWorkbookObjectOverlayHost, placeWorkbookObject} from "./workbook-object-overlay-placement";
import type {GridRenderTransaction} from "./transaction";
import type {GridRootScrollbarModel} from "./grid-root-scrollbar-model";
import {createWorkbookObjectResizeHandles} from "./workbook-object-resize-handles";

/** Cull before resolving chart samples; scrolling reuses semantic version data. */
export function createWorkbookChartOverlays(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics,
  transaction: GridRenderTransaction, scrollbars: GridRootScrollbarModel, zoom = 1) {
  const {gestureKey, clipRect} = createWorkbookObjectOverlayHost(snapshot.workbook.revision, transaction, scrollbars, zoom);
  const settings = snapshot.workbook.settings;
  const format = (value: number, displayFormat: string) => formatCellValue({input: "", value: {kind: "number", value}, format: displayFormat ? {displayFormat} : undefined},
    settings.locale, settings.dateOrderPreference, settings.decimalSeparator, settings.thousandsSeparator, settings.functionLanguage);
  let source: ReturnType<typeof snapshot.workbook.objects>;
  try {source = snapshot.workbook.objects(snapshot.activeSheetId);}
  catch (error) {return {gestureKey, clipRect, objects: [], readError: error instanceof Error ? error.message : String(error)};}
  const objects = source.flatMap((object, objectIndex) => {
    if (object.kind !== "chart") return [];
    const placement = placeWorkbookObject(object.anchor, layout, transaction, clipRect, zoom);
    if (!placement) return [];
    const {rect, sheetRect} = placement;
    const read = getWorkbookChartReadModel(snapshot, object.id)!;
    const chartViewModel = read.readError ? null : createChartPointRenderViewModel({data: read.data, chart: object.chart, fallbackTitle: object.name,
      formatValue: value => format(value, read.valueDisplayFormat ?? ""), formatAxisValue: format});
    let pivotFields: ReturnType<typeof getWorkbookPivotChartFieldsReadModel> = null, pivotFieldsError: string | null = null;
    try {pivotFields = getWorkbookPivotChartFieldsReadModel(snapshot, object.id);} catch (error) {pivotFieldsError = error instanceof Error ? error.message : String(error);}
    const handles = createWorkbookObjectResizeHandles(rect);
    return [{id: object.id, name: object.name, rect, sheetRect, handles, zIndex: objectIndex + 1, chartViewModel, pivotFields, pivotFieldsError, readError: read.readError,
      interactive: !snapshot.editing, selected: snapshot.selectedSheetObjectId === object.id, deleteCommand: read.deleteCommand}];
  });
  return {gestureKey, clipRect, objects, readError: null};
}
export type WorkbookChartOverlayViewModel = ReturnType<typeof createWorkbookChartOverlays>;
