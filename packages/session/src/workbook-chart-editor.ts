import {ownData, type Immutable} from "@msheet/core/owned-data";
import type {ChartAxisGroup, ChartAxisSpec, ChartDataLabelsSpec, ChartDataOptions, ChartLegendSpec, ChartSeriesStyle, ChartStyleSpec,
  ChartType, ChartSourceOrientation, CellCoord, SelectionRange} from "@msheet/core/types";
import type {ChartDataSource, ChartRangeReference} from "@msheet/workbook-runtime";
import type {WorkbookSession, WorkbookSessionCommand} from "./workbook-session";
import type {SpreadsheetChartAxisKey, SpreadsheetChartDisplayOptionsPatch, SpreadsheetChartSeriesNameInput, SpreadsheetChartSeriesRangeTarget,
  SpreadsheetSheetObjectCommand} from "./sheet-object-session";
import type {WorkbookChartPresentationPatch} from "./workbook-chart-presentation";
import type {WorkbookChartSeriesPresentationPatch} from "./workbook-chart-series-presentation";
import type {WorkbookChartReferenceHighlightSource} from "./workbook-chart-reference-highlights";
import {getWorkbookChartPanelReadModel} from "./workbook-chart-panel-read-model";
import {getWorkbookChartSeriesReadModel} from "./workbook-chart-series-read-model";
import {
  prepareWorkbookChartReferenceCommand,
  type WorkbookChartReferenceDraft,
} from "./workbook-chart-reference-command";
import {
  formatWorkbookChartReference,
  resolveWorkbookChartReferenceInput,
} from "./workbook-chart-reference-input";
import {reconcileWorkbookSessionSelection} from "./workbook-session-selection";

export interface WorkbookChartSelectionCapture {
  readonly sheetId: string;
  readonly ranges: readonly Immutable<SelectionRange>[];
  readonly activeCell?: Readonly<CellCoord>;
}
/** One editor owner and stable command ports; reads capture the version shown to the user. */
export function createWorkbookChartEditor(session: WorkbookSession, objectId: string) {
  let displayed = session.snapshot(), disposed = false;
  const read = () => {
    if (disposed) return null;
    displayed = session.snapshot();
    const object = displayed.workbook.object(objectId);
    return object?.kind === "chart" && displayed.workbook.sheets.some(sheet => sheet.id === object.sheetId && sheet.visibility === "visible")
      ? getWorkbookChartPanelReadModel(displayed, objectId) : null;
  };
  const target = (id: string) => {
    if (disposed || id !== objectId) return null;
    const object = displayed.workbook.object(objectId);
    return object?.kind === "chart" ? {objectId, sheetId: object.sheetId, expectedRevision: displayed.workbook.revision} : null;
  };
  let queue: Promise<unknown> = Promise.resolve(), queued = 0, lastOwnedRevision = -1;
  const ownedRevisions = new Set<number>();
  const execute = (input: Extract<WorkbookSessionCommand, {kind: `session.${string}` | "workbook.rememberColor"}> | null): Promise<boolean> => {
    if (disposed || !input) return Promise.resolve(false);
    const command = ownData(input) as typeof input;
    if (queued++ === 0) {
      lastOwnedRevision = session.snapshot().workbook.revision;
      ownedRevisions.clear(); ownedRevisions.add(lastOwnedRevision);
    }
    const run = queue.then(async () => {
      if (disposed) return false;
      const revision = session.snapshot().workbook.revision;
      // Rebase only across this editor's uninterrupted, owned publications.
      // External edits and old panel snapshots retain the normal stale guard.
      const next = "expectedRevision" in command && typeof command.expectedRevision === "number"
        && revision === lastOwnedRevision && ownedRevisions.has(command.expectedRevision)
        ? {...command, expectedRevision: revision} : command;
      const outcome = await session.execute(next);
      if (outcome.status === "rejected") throw new Error(outcome.message);
      if (outcome.status === "committed" && outcome.commit.before.revision === lastOwnedRevision) {
        lastOwnedRevision = outcome.commit.after.revision;
        if (!["session.patchChartSeriesPresentation", "session.patchChartPresentation", "session.setChartCategoryColor", "workbook.rememberColor"].includes(next.kind))
          ownedRevisions.clear(); // Source/series edits can change the meaning of captured indexes.
        ownedRevisions.add(lastOwnedRevision);
      }
      return !disposed && outcome.status === "committed";
    });
    queue = run.catch(() => {}).finally(() => {if (--queued === 0) ownedRevisions.clear();});
    return run;
  };
  const patch = (id: string, patch: WorkbookChartPresentationPatch) => {
    const owner = target(id); return execute(owner ? {...owner, kind: "session.patchChartPresentation", patch} : null);
  };
  const seriesTarget = (id: string, position: number) => {
    const owner = target(id), model = owner ? getWorkbookChartSeriesReadModel(displayed, id) : null;
    if (!owner || !Number.isSafeInteger(position) || position < 0 || !model?.items[position]?.target) return null;
    return {...owner, target: model.items[position].target, index: model.items[position].index};
  };
  const patchSeries = (id: string, position: number, patch: WorkbookChartSeriesPresentationPatch) => {
    const target = seriesTarget(id, position);
    if (!target) return execute(null);
    const {index: _index, ...owner} = target;
    return execute({...owner, kind: "session.patchChartSeriesPresentation", patch});
  };
  const source = (id: string, source: Immutable<ChartDataSource> | undefined) => {
    const owner = target(id); return execute(owner ? {...owner, kind: "session.setChartSource", source: source ?? null} : null);
  };
  const selection = () => {const current = session.snapshot(); return {activeSheetId: current.activeSheetId,
    selectionRanges: current.selection.ranges.map(range => ({start: {...range.start}, end: {...range.end}}))};};
  const clearHighlight = () => {
    if (!disposed && session.snapshot().chartReference?.objectId === objectId) session.setChartReference(null);
    return true;
  };
  const commands = {
    close: () => {if (disposed) return false; clearHighlight(); session.selectSheetObject(null); return true;},
    clearSourceHighlight: clearHighlight,
    // Replacement highlights are derived by referenceCommands.highlight.
    setSourceHighlight: () => false,
    dispatchCommand: (command: SpreadsheetSheetObjectCommand) => {
      if (command.kind !== "updateChartSpec" || command.spec.pivotChart !== false || Object.keys(command.spec).length !== 1) return Promise.resolve(false);
      const owner = target(command.objectId);
      return execute(owner ? {...owner, kind: "session.convertPivotChart"} : null);
    },
    getCurrentSelection: selection,
    formatSourceRange: (range: Pick<SelectionRange, "start" | "end">) => formatWorkbookChartReference({sheetId: displayed.activeSheetId, range}),
    parseSourceRangeText: (text: string) => {
      const parsed = resolveWorkbookChartReferenceInput(displayed.workbook, displayed.activeSheetId, text);
      return parsed.ok && parsed.reference.range ? {start: {...parsed.reference.range.start}, end: {...parsed.reference.range.end}} : null;
    },
    selectObject: (id: string | null) => !disposed && (id === null || id === objectId) && session.selectSheetObject(id),
    rememberCustomColor: (color: string) => execute({kind: "workbook.rememberColor", color}),
    setTitle: (id: string, title: string) => patch(id, {title}),
    setLegendVisible: (id: string, showLegend: boolean) => patch(id, {showLegend}),
    updateLegend: (id: string, legend: Partial<ChartLegendSpec>) => patch(id, {legend}),
    updateAxis: (id: string, axis: SpreadsheetChartAxisKey, value: Partial<ChartAxisSpec> | null) => patch(id, {axes: {[axis]: value}}),
    updateStyle: (id: string, style: Partial<ChartStyleSpec>) => patch(id, {style}),
    updateDataLabels: (id: string, dataLabelOptions: Partial<ChartDataLabelsSpec>) => patch(id, {dataLabelOptions}),
    updateDataOptions: (id: string, dataOptions: Partial<ChartDataOptions>) => patch(id, {dataOptions}),
    updateDisplayOptions: (id: string, value: SpreadsheetChartDisplayOptionsPatch) => patch(id, value),
    setType: (id: string, chartType: ChartType) => {const owner = target(id); return execute(owner ? {...owner, kind: "session.setChartType", chartType} : null);},
    updateSource: source,
    setSourceRange: (id: string, range: SelectionRange, sourceSheetId?: string) => {const owner = target(id);
      return execute(owner ? {...owner, kind: "session.setChartSourceRange", range, sourceSheetId} : null);},
    setSourceOrientation: (id: string, orientation: ChartSourceOrientation) => {const owner = target(id);
      return execute(owner ? {...owner, kind: "session.setChartSourceOrientation", orientation} : null);},
    setCategorySource: (id: string, source: Immutable<ChartRangeReference> | undefined) => {const owner = target(id);
      return execute(owner ? {...owner, kind: "session.setChartCategorySource", source: source ?? null} : null);},
    setCategoryColor: (id: string, categoryIndex: number, color: string | undefined) => {const owner = target(id);
      return execute(owner ? {...owner, kind: "session.setChartCategoryColor", categoryIndex, color: color ?? null} : null);},
    setSeriesColor: (id: string, position: number, color: string | undefined) => patchSeries(id, position, {color: color ?? null}),
    patchSeriesStyle: (id: string, position: number, stylePatch: ChartSeriesStyle) => patchSeries(id, position, {stylePatch}),
    setSeriesStyle: (id: string, position: number, style: ChartSeriesStyle | undefined) => patchSeries(id, position, {style: style ?? null}),
    setSeriesType: (id: string, position: number, chartType: ChartType | undefined) => patchSeries(id, position, {chartType: chartType ?? null}),
    setSeriesAxisGroup: (id: string, position: number, axisGroup: ChartAxisGroup) => patchSeries(id, position, {axisGroup}),
    setSeriesName: (id: string, position: number, input: SpreadsheetChartSeriesNameInput) => {
      const owner = seriesTarget(id, position);
      if (!owner) return execute(null);
      if (owner.target.kind === "pivot") return input.kind === "cell" ? execute(null) : patchSeries(id, position, {name: input.kind === "text" ? input.text : null});
      const {target: _target, index, ...common} = owner;
      return execute({...common, kind: "session.setChartSeriesName", seriesIndex: index, input});
    },
    setSeriesRange: (id: string, position: number, role: SpreadsheetChartSeriesRangeTarget, source: Immutable<ChartRangeReference> | undefined) => {
      const owner = seriesTarget(id, position);
      if (!owner || owner.target.kind === "pivot") return execute(null);
      const {target: _target, index, ...common} = owner;
      return execute({...common, kind: "session.setChartSeriesRange", seriesIndex: index, role, source: source ?? null});
    },
    addSeries: (id: string, source: Immutable<ChartRangeReference>, options?: {name?: string; color?: string}) => {
      const owner = target(id); return execute(owner ? {...owner, kind: "session.addChartSeries", source, name: options?.name, color: options?.color} : null);
    },
    moveSeries: (id: string, position: number, toPosition: number) => {
      const from = seriesTarget(id, position), to = seriesTarget(id, toPosition);
      if (!from || !to || from.target.kind === "pivot") return execute(null);
      const {target: _target, index, ...common} = from;
      return execute({...common, kind: "session.moveChartSeries", seriesIndex: index, toIndex: to.index});
    },
    removeSeries: (id: string, position: number) => {
      const owner = seriesTarget(id, position);
      if (!owner || owner.target.kind === "pivot") return execute(null);
      const {target: _target, index, ...common} = owner;
      return execute({...common, kind: "session.removeChartSeries", seriesIndex: index});
    },
  };
  const referenceCommands = {
    submit: (draft: WorkbookChartReferenceDraft) => {
      if (disposed || draft.objectId !== objectId) return Promise.resolve(false);
      const prepared = prepareWorkbookChartReferenceCommand(displayed, draft);
      return execute(prepared.ok ? prepared.command : null);
    },
    highlight: (source: WorkbookChartReferenceHighlightSource | null) => {
      if (disposed) return;
      if (source === null) {
        // Child effect cleanup can run before the editor's owner is disposed.
        // The host may already have retired the underlying workbook session.
        try {clearHighlight();} catch {/* No live highlight remains to clear. */}
        return;
      }
      if (source.objectId === objectId) session.setChartReference(source);
    },
  };
  return {objectId, commands, referenceCommands, read,
    captureSelection: (): WorkbookChartSelectionCapture => {const snapshot = session.snapshot(); return ownData({sheetId: snapshot.activeSheetId,
      ranges: snapshot.selection.ranges, activeCell: snapshot.selection.activeCell});},
    restoreSelection: (capture: WorkbookChartSelectionCapture) => {
      if (disposed || !capture.ranges.length) return;
      const restored = reconcileWorkbookSessionSelection(session.snapshot().workbook.sheets, {activeSheetId: capture.sheetId,
        selection: {activeCell: capture.activeCell ?? capture.ranges[0].start, ranges: capture.ranges}});
      session.select(restored.activeSheetId, restored.selection);
    },
    dispose: () => {if (disposed) return; try {clearHighlight();} catch {/* Host may already have disposed its session. */} disposed = true;},
  };
}
