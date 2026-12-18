import {canPickWorkbookFormulaReference} from "@msheet/session/runtime";
import {getWorkbookHeaderResizeReadModel} from "@msheet/session/runtime";
import {createWorkbookPivotOutline} from "./workbook-pivot-outline";
import {createWorkbookPivotReportFilterOverlays} from "./workbook-pivot-report-filter-overlay";
import {createWorkbookPivotMemberOverlays} from "./workbook-pivot-member-overlay";
import {createWorkbookPivotFieldOverlays} from "./workbook-pivot-field-overlay";
import {getWorkbookPageLayoutReadModel} from "@msheet/session/runtime";
import {createGridPageLayoutViewModel, NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL, type GridPageViewMode, type GridPageLayoutViewModel} from "./page-layout-view-model";
const pageLayouts = new WeakMap<WorkbookSessionSnapshot["workbook"], Map<string, {layout: object; modes: Partial<Record<GridPageViewMode, GridPageLayoutViewModel>>}>>();
function pageLayout(snapshot: WorkbookSessionSnapshot, layout: Parameters<typeof createGridPageLayoutViewModel>[0]["layout"], mode: GridPageViewMode = "normal") {
  if (mode === "normal") return NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL;
  let sheets = pageLayouts.get(snapshot.workbook);
  if (!sheets) {sheets = new Map(); pageLayouts.set(snapshot.workbook, sheets);}
  let cached = sheets.get(snapshot.activeSheetId);
  if (!cached || cached.layout !== layout) {cached = {layout, modes: {}}; sheets.set(snapshot.activeSheetId, cached);}
  return cached.modes[mode] ??= createGridPageLayoutViewModel({layout, mode, sheet: getWorkbookPageLayoutReadModel(snapshot)});
}
import {createWorkbookOutlineOverlay} from "./workbook-outline-overlay";
import {createWorkbookImageOverlays} from "./workbook-image-overlay";
import {createWorkbookSlicerOverlays} from "./workbook-slicer-overlay";
import {createWorkbookChartOverlays} from "./workbook-chart-overlay";
import {createWorkbookValidationControlOverlay} from "./workbook-validation-control-overlay";
import type {WorkbookAutofillPreview} from "./workbook-autofill";
import {getWorkbookAutofillReadModel, getWorkbookTableResizeReadModel} from "@msheet/session/runtime";
import {normalizeBounds} from "@msheet/core/bounds";
import type {TableResizePreview} from "./table-resize-overlay";
import { hitTestGridHeader } from "./header-hit-testing";
import { getBoundsLayoutRect } from "@msheet/grid-layout";
import { getWorkbookCellReadModel } from "@msheet/session/runtime";
import { hitTestGridRootScrollbar } from "./grid-root-scrollbar-model";
import { getGridCellAtPoint, type GridHitTestPoint } from "./grid-hit-testing";
import { getWorkbookReferenceHighlightsReadModel, getWorkbookSelectionSpillReadModel, type WorkbookSessionSnapshot } from "@msheet/session/runtime";
import { createGridFrameModel } from "./grid-frame-model";
import { createGridWindowModel } from "./grid-window-model";
import { createWorkbookGridWindowInput, type WorkbookGridWindowOptions } from "./workbook-grid-window";
import { createWorkbookCanvasCellSource } from "./workbook-canvas-cell-source";
import { createWorkbookCheckboxOverlays } from "./workbook-checkbox-overlay";
import type { GridViewportState } from "./grid-viewport-state";
import { createWorkbookEditorOverlay } from "./workbook-editor-overlay";
import { createWorkbookTableTotalOverlay } from "./workbook-table-total-overlay";
import { createWorkbookTableFilterOverlays } from "./workbook-table-filter-overlay";

const sheetTables = new WeakMap<object, Map<string, readonly WorkbookSessionSnapshot["workbook"]["tables"][string][]>>();
function tablesForSheet(workbook: WorkbookSessionSnapshot["workbook"], sheetId: string) {
  let sheets = sheetTables.get(workbook.contentIdentity);
  if (!sheets) {sheets = new Map(); sheetTables.set(workbook.contentIdentity, sheets);}
  let tables = sheets.get(sheetId);
  if (!tables) {tables = Object.values(workbook.tables).filter(table => table.sheetId === sheetId); sheets.set(sheetId, tables);}
  return tables;
}

/** Capture once at the host boundary so every pane and overlay agrees. */
export function createWorkbookGridFrame(snapshot: WorkbookSessionSnapshot, viewport: GridViewportState,
  options: WorkbookGridWindowOptions & {readonly showFormulas?: boolean; readonly pageViewMode?: GridPageViewMode} = {}, tableResizePreview: TableResizePreview | null = null, autofillPreview: WorkbookAutofillPreview | null = null) {
  const zoom = snapshot.workbook.sheet(snapshot.activeSheetId).zoom / 100;
  const input = createWorkbookGridWindowInput(snapshot, options), window = createGridWindowModel({...input, viewport: {...viewport}});
  const workbook = snapshot.workbook, sheet = workbook.sheet(snapshot.activeSheetId);
  const selection = {activeCell: {...snapshot.selection.activeCell}, ranges: snapshot.selection.ranges.map(range =>
    ({start: {...range.start}, end: {...range.end}}))};
  const editingCell = snapshot.editing?.sheetId === sheet.id ? {...snapshot.editing.cell} : null;
  const tables = tablesForSheet(workbook, sheet.id);
  const cellSource = createWorkbookCanvasCellSource(snapshot, input.layout, {scale: zoom, showFormulas: options.showFormulas});
  const references = getWorkbookReferenceHighlightsReadModel(snapshot);
  const autofill = snapshot.formatPainter ? null : getWorkbookAutofillReadModel(snapshot);
  const tableResize = snapshot.formatPainter ? null : getWorkbookTableResizeReadModel(snapshot);
  const frame = createGridFrameModel({layout: input.layout, renderTransaction: window.renderTransaction, visibleWindow: window.visibleWindow,
    pageLayout: pageLayout(snapshot, input.layout, options.pageViewMode),
    showGridlines: sheet.showGridlines, headerSelection: selection,
    cellModel: {sourceProvider: cellSource, tables},
    borderState: {borderEdges: snapshot.workbook.resolvedBorders(snapshot.activeSheetId), merges: sheet.merges ?? {},
      hiddenRows: {}, hiddenColumns: {}, visibilityFromLayout: true},
    fillModel: {autofillEnabled: !!autofill, selection, editingCell, spillAnchor: getWorkbookSelectionSpillReadModel(snapshot)},
    tableModel: {activeCell: selection.activeCell, activeSheetId: sheet.id, editingCell, tables: tableResize ? tables : []},
    tableResizePreview, previewBounds: autofillPreview?.command ? autofillPreview.bounds : null,
    clipboardModel: {activeSheetId: sheet.id, clipboard: snapshot.clipboard ? {
      bounds: normalizeBounds(snapshot.clipboard.range), sourceSheetId: snapshot.clipboard.sheetId,
      ranges: snapshot.clipboard.ranges.map(normalizeBounds),
    } : null, clipboardMode: snapshot.clipboard?.mode ?? null, showClipboardOverlay: snapshot.clipboardOverlayVisible},
    refHighlightModel: {activeSheetName: sheet.name, editingSheetName: snapshot.editing
      ? workbook.sheets.find(sheet => sheet.id === snapshot.editing!.sheetId)?.name : undefined,
      formulaRefs: references.status === "available" ? references.refs.map(ref => ({...ref, cells: ref.cells.map(cell => ({...cell}))})) : []},
  });
  const focusedCell = getWorkbookCellReadModel(snapshot, snapshot.selectionFocus);
  return {foregroundCacheKey: cellSource.renderKey, tableSelectionTables: snapshot.formatPainter || canPickWorkbookFormulaReference(snapshot) ? [] : tables, headerResize: getWorkbookHeaderResizeReadModel(snapshot), resizeSelection: snapshot.selection, autofill, tableResize, revision: workbook.revision, sheetId: snapshot.activeSheetId, zoom, canResize: snapshot.editing === null && !snapshot.formatPainter,
    selectionCursor: snapshot.formatPainter ? "crosshair" as const : undefined,
    sheetIds: Object.freeze(snapshot.workbook.sheets.map(sheet => sheet.id)), selectionFocus: snapshot.selectionFocus,
    selectionFocusRect: getBoundsLayoutRect(input.layout, focusedCell.bounds), frame, scrollbarModel: window.scrollbarModel,
    pivotOutline: createWorkbookPivotOutline(snapshot, input.layout, window.renderTransaction, window.scrollbarModel),
    pivotMembers: createWorkbookPivotMemberOverlays(snapshot, input.layout, window.renderTransaction, window.scrollbarModel),
    pivotFields: createWorkbookPivotFieldOverlays(snapshot, input.layout, window.renderTransaction, window.scrollbarModel),
    pivotReportFilters: createWorkbookPivotReportFilterOverlays(snapshot, input.layout, window.renderTransaction, window.scrollbarModel),
    outlines: createWorkbookOutlineOverlay(snapshot, input.layout, window.renderTransaction),
    editor: createWorkbookEditorOverlay(snapshot, input.layout, window.renderTransaction, zoom, window.scrollbarModel),
    slicers: createWorkbookSlicerOverlays(snapshot, input.layout, window.renderTransaction, window.scrollbarModel, zoom),
    images: createWorkbookImageOverlays(snapshot, input.layout, window.renderTransaction, window.scrollbarModel, zoom),
    charts: createWorkbookChartOverlays(snapshot, input.layout, window.renderTransaction, window.scrollbarModel, zoom),
    validationControl: snapshot.formatPainter ? null : createWorkbookValidationControlOverlay(snapshot, input.layout, window.renderTransaction, window.scrollbarModel),
    tableTotal: snapshot.formatPainter ? null : createWorkbookTableTotalOverlay(snapshot, input.layout, window.renderTransaction, window.scrollbarModel),
    tableFilters: snapshot.formatPainter ? [] : createWorkbookTableFilterOverlays(snapshot, input.layout, window.renderTransaction, window.scrollbarModel),
    checkboxes: snapshot.formatPainter ? [] : createWorkbookCheckboxOverlays(snapshot, input.layout, window.renderTransaction, window.scrollbarModel)};
}

/** Body-only hit testing over the same captured transaction used for painting. */
export function hitTestWorkbookGridCell(model: ReturnType<typeof createWorkbookGridFrame>, point: GridHitTestPoint) {
  const rect = model.frame.renderTransaction.sheetSurfaceRect;
  if (!Number.isFinite(point.x) || !Number.isFinite(point.y) || point.x < rect.left || point.y < rect.top
    || point.x >= rect.left + rect.width || point.y >= rect.top + rect.height) return null;
  if (hitTestGridRootScrollbar({point, scrollbarModel: model.scrollbarModel})) return null;
  const corner = model.scrollbarModel.corner;
  if (corner && point.x >= corner.left && point.y >= corner.top) return null;
  return getGridCellAtPoint({point, layout: model.frame.layout, renderTransaction: model.frame.renderTransaction});
}

/** Header selection targets omit resize geometry, which remains renderer-owned. */
export function hitTestWorkbookGridHeader(model: ReturnType<typeof createWorkbookGridFrame>, point: GridHitTestPoint) {
  if (!Number.isFinite(point.x) || !Number.isFinite(point.y) || hitTestGridRootScrollbar({point, scrollbarModel: model.scrollbarModel})) return null;
  const hit = hitTestGridHeader({layout: model.frame.layout, renderTransaction: model.frame.renderTransaction, point});
  return !hit ? null : hit.kind === "corner" ? {kind: "all" as const}
    : hit.kind === "row" ? {kind: "row" as const, index: hit.row} : {kind: "column" as const, index: hit.col};
}
