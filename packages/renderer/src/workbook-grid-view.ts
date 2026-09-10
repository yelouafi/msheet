import type {GridPageViewMode} from "./page-layout-view-model";
import type {createWorkbookGridFrame} from "./workbook-grid-frame";
import type {WorkbookSessionSnapshot} from "@msheet/session/runtime";
import {hitTestGridSplitPaneBar, resolveGridSplitPaneDragRatio, type GridSplitPaneAxis, type GridSplitPanePreference} from "./split-pane-view-model";
const noSplit = Object.freeze({horizontalRatio: null, verticalRatio: null});
const normalizeRatio = (value: unknown): number | null => typeof value === "number" && Number.isFinite(value) ? Math.max(0.05, Math.min(0.95, value)) : null;
const normalizeSplit = (value: Partial<GridSplitPanePreference> | null | undefined) => Object.freeze({horizontalRatio: normalizeRatio(value?.horizontalRatio), verticalRatio: normalizeRatio(value?.verticalRatio)});
export interface WorkbookGridViewSettings {
  readonly zoomPercent: number;
  readonly worksheetViewMode: GridPageViewMode;
  readonly showHeadings: boolean;
  readonly showFormulas: boolean;
}
const normalizeZoom = (value: number) => Number.isFinite(value) ? Math.max(50, Math.min(200, Math.round(value))) : 100;

/** Renderer-owned view settings; browser persistence and chrome stay with the host. */
export function createWorkbookGridView(initial: Partial<WorkbookGridViewSettings> & {splitPreferences?: Record<string, Partial<GridSplitPanePreference>>} = {}, onListenerError: (error: unknown) => void = () => {}) {
  let settings: WorkbookGridViewSettings = {worksheetViewMode: initial.worksheetViewMode ?? "normal", zoomPercent: normalizeZoom(initial.zoomPercent ?? 100),
    showHeadings: initial.showHeadings ?? true, showFormulas: initial.showFormulas ?? false};
  let sheetId: string | undefined;
  let drag: {id: number; sheetId: string; axis: GridSplitPaneAxis; preference: GridSplitPanePreference; bounds: {left: number; top: number; width: number; height: number}} | null = null;
  let splits: Readonly<Record<string, GridSplitPanePreference>> = Object.freeze(Object.fromEntries(Object.entries(initial.splitPreferences ?? {}).map(([id, value]) => [id, normalizeSplit(value)])));
  const splitPreference = () => sheetId ? splits[sheetId] ?? noSplit : noSplit;
  const model = () => Object.freeze({...settings, sheetId, splitPreference: splitPreference(), splitPreferences: splits, canZoomIn: settings.zoomPercent < 200, canZoomOut: settings.zoomPercent > 50,
    canResetZoom: settings.zoomPercent !== 100, options: Object.freeze({zoom: settings.zoomPercent / 100, showHeadings: settings.showHeadings, showFormulas: settings.showFormulas, ...(settings.worksheetViewMode !== "normal" ? {pageViewMode: settings.worksheetViewMode} : {}), ...(sheetId ? {splitPaneSheetId: sheetId, splitPane: Object.freeze({preference: splitPreference()})} : {})})});
  let snapshot = model();
  const listeners = new Set<() => void>();
  const publish = () => {
    snapshot = model();
    for (const listener of [...listeners]) {
      try {listener();} catch (error) {try {onListenerError(error);} catch { /* Reporting cannot prevent view publication. */ }}
    }
  };
  const setSplit = (id: string, preference: Partial<GridSplitPanePreference> | null) => {
    const next = normalizeSplit(preference), current = splits[id] ?? noSplit;
    if (next.horizontalRatio === current.horizontalRatio && next.verticalRatio === current.verticalRatio) return;
    splits = Object.freeze({...splits, [id]: next}); publish();
  };
  const update = (patch: Partial<WorkbookGridViewSettings>) => {
    const next = {...settings, ...patch};
    if (typeof next.showHeadings !== "boolean" || typeof next.showFormulas !== "boolean") throw new TypeError("Expected boolean view settings.");
    if (next.worksheetViewMode === settings.worksheetViewMode && next.zoomPercent === settings.zoomPercent && next.showHeadings === settings.showHeadings && next.showFormulas === settings.showFormulas) return;
    settings = next; publish();
  };
  if (!["normal", "page-layout", "page-break-preview"].includes(settings.worksheetViewMode)) throw new TypeError("Invalid worksheet view mode.");
  if (typeof settings.showHeadings !== "boolean" || typeof settings.showFormulas !== "boolean") throw new TypeError("Expected boolean view settings.");
  return Object.freeze({snapshot: () => snapshot,
    subscribe: (listener: () => void) => {listeners.add(listener); return () => {listeners.delete(listener);};},
    reconcile: (session: WorkbookSessionSnapshot) => {
      const live = new Set(session.workbook.sheets.map(sheet => sheet.id));
      const next = Object.fromEntries(Object.entries(splits).filter(([id]) => live.has(id)));
      const sheet = session.workbook.sheet(session.activeSheetId);
      if (drag && (drag.sheetId !== sheet.id || sheet.frozenRows || sheet.frozenColumns)) drag = null;
      if (sheet.frozenRows || sheet.frozenColumns) delete next[sheet.id];
      const changed = sheetId !== sheet.id || Object.keys(next).length !== Object.keys(splits).length;
      sheetId = sheet.id;
      if (changed) {splits = Object.freeze(next); publish();}
    },
    beginSplitDrag: (frame: ReturnType<typeof createWorkbookGridFrame>, id: number, point: {x: number; y: number}) => {
      const split = frame.frame.renderTransaction.splitPane;
      if (!split?.enabled || !Number.isSafeInteger(id) || id < 0 || !Number.isFinite(point.x) || !Number.isFinite(point.y)) return false;
      const bar = hitTestGridSplitPaneBar(split, point);
      if (!bar) return false;
      drag = {id, sheetId: frame.sheetId, axis: bar.axis, preference: splits[frame.sheetId] ?? noSplit, bounds: {...split.dragBounds}};
      return true;
    },
    moveSplitDrag: (frame: ReturnType<typeof createWorkbookGridFrame>, id: number, point: {x: number; y: number}) => {
      if (!drag || drag.id !== id || !Number.isFinite(point.x) || !Number.isFinite(point.y)) return false;
      const bounds = frame.frame.renderTransaction.sheetSurfaceRect;
      if (frame.sheetId !== drag.sheetId || bounds.left !== drag.bounds.left || bounds.top !== drag.bounds.top || bounds.width !== drag.bounds.width || bounds.height !== drag.bounds.height) {drag = null; return false;}
      const ratio = resolveGridSplitPaneDragRatio({axis: drag.axis, point, surfaceRect: drag.bounds});
      setSplit(drag.sheetId, {...(splits[drag.sheetId] ?? noSplit), [drag.axis === "horizontal" ? "horizontalRatio" : "verticalRatio"]: ratio});
      return true;
    },
    endSplitDrag: (id: number) => {if (!drag || drag.id !== id) return false; drag = null; return true;},
    cancelSplitDrag: (id?: number) => {
      if (!drag || id !== undefined && drag.id !== id) return false;
      const previous = drag; drag = null; setSplit(previous.sheetId, previous.preference); return true;
    },
    stepSplitDivider: (frame: ReturnType<typeof createWorkbookGridFrame>, axis: GridSplitPaneAxis, direction: -1 | 1) => {
      if (direction !== -1 && direction !== 1) return;
      const split = frame.frame.renderTransaction.splitPane, bar = split?.bars.find(bar => bar.axis === axis);
      if (!bar || !split) return;
      const point = {x: bar.rect.left + bar.rect.width / 2 + (axis === "vertical" ? direction * 10 : 0), y: bar.rect.top + bar.rect.height / 2 + (axis === "horizontal" ? direction * 10 : 0)};
      setSplit(frame.sheetId, {...(splits[frame.sheetId] ?? noSplit), [axis === "horizontal" ? "horizontalRatio" : "verticalRatio"]:
        resolveGridSplitPaneDragRatio({axis, point, surfaceRect: split.dragBounds})});
    },
    setSplitRatio: (id: string, axis: GridSplitPaneAxis, ratio: number | null) => {
      if (axis !== "horizontal" && axis !== "vertical") throw new TypeError("Invalid split axis.");
      setSplit(id, {...(splits[id] ?? noSplit), [axis === "horizontal" ? "horizontalRatio" : "verticalRatio"]: ratio});
    },
    removeSplit: (id: string) => setSplit(id, null),
    setWorksheetViewMode: (worksheetViewMode: GridPageViewMode) => {
      if (!["normal", "page-layout", "page-break-preview"].includes(worksheetViewMode)) throw new TypeError("Invalid worksheet view mode.");
      update({worksheetViewMode});
    },
    setZoom: (value: number) => update({zoomPercent: normalizeZoom(value)}),
    stepZoom: (direction: -1 | 1) => {
      if (direction !== -1 && direction !== 1) throw new TypeError("Expected a zoom direction.");
      update({zoomPercent: normalizeZoom(settings.zoomPercent + direction * 10)});
    },
    setShowHeadings: (showHeadings: boolean) => update({showHeadings}),
    setShowFormulas: (showFormulas: boolean) => update({showFormulas}),
  });
}
export type WorkbookGridView = ReturnType<typeof createWorkbookGridView>;
