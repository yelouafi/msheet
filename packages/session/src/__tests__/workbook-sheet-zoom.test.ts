import {describe, expect, it, vi} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core";
import {createSelection} from "@msheet/core/selection";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookToolbarSheetViewReadModel, createWorkbookSheetZoomCommand} from "../workbook-toolbar-sheet-view";
import {createWorkbookChartEditor} from "../workbook-chart-editor";
import {createWorkbookPanelCommandQueue} from "../workbook-panel-command-queue";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {WorkbookHistoryTimeline} from "../workbook-history-timeline";
import {getWorkbookAutofillReadModel} from "../workbook-autofill";

const zoom = (value: number) => ({kind: "sheet.setZoom" as const, sheetId: "sheet-1", zoom: value});
const write = (input: string) => ({kind: "cells.write" as const, sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]});
const cell = {row: 0, col: 0};

for (const resolver of [false, true]) describe(`sheet zoom with row-height resolver ${resolver}`, () => {
  function create() {
    const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
    if (resolver) session.attachRowHeightResolver(() => ({updates: [], automaticRows: []}));
    return session;
  }
  it("undoes and redoes the previous edit while carrying zoom and preserving both history depths", async () => {
    const session = create();
    try {
      await session.execute(write("42"));
      expect(await session.execute(zoom(80))).toMatchObject({status: "committed", commit: {historyTransparent: true}});
      expect(session.snapshot().history).toEqual({undoDepth: 1, redoDepth: 0});
      expect((await session.undo())?.status).toBe("committed");
      expect(session.snapshot().workbook.cell("sheet-1", cell)).toBeUndefined();
      expect(session.snapshot().workbook.sheet("sheet-1").zoom).toBe(80);
      expect(session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 1});
      expect((await session.redo())?.status).toBe("committed");
      expect(session.snapshot().workbook.cell("sheet-1", cell)?.value).toEqual({kind: "number", value: 42});
      expect(session.snapshot().workbook.sheet("sheet-1").zoom).toBe(80);
      expect(session.snapshot().history).toEqual({undoDepth: 1, redoDepth: 0});
      await session.undo();
      await session.execute(zoom(120));
      expect(session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 1});
      expect((await session.redo())?.status).toBe("committed");
      expect(session.snapshot().workbook.cell("sheet-1", cell)?.input).toBe("42");
      expect(session.snapshot().workbook.sheet("sheet-1").zoom).toBe(120);
      expect(session.snapshot().history).toEqual({undoDepth: 1, redoDepth: 0});
    } finally {session.dispose();}
  });
  it("carries zoom through multiple undo boundaries and carries its absent default", async () => {
    const session = create();
    try {
      await session.execute(write("first")); await session.execute(write("second"));
      await session.execute(zoom(80)); await session.undo(); await session.undo();
      expect(session.snapshot().workbook.cell("sheet-1", cell)).toBeUndefined();
      expect(session.snapshot().workbook.sheet("sheet-1").zoom).toBe(80);
      expect(session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 2});
      await session.execute(zoom(100)); await session.redo(); await session.redo();
      expect(session.snapshot().workbook.cell("sheet-1", cell)?.input).toBe("second");
      expect(session.snapshot().workbook.document().sheets["sheet-1"]).not.toHaveProperty("zoom");
      expect(session.snapshot().history).toEqual({undoDepth: 2, redoDepth: 0});
    } finally {session.dispose();}
  });
  it("carries distinct zooms on all sheets through editing, creation undo and redo", async () => {
    const session = create();
    try {
      await session.execute(zoom(80));
      await session.execute({kind: "sheet.create", name: "Second"});
      await session.execute({kind: "sheet.setZoom", sheetId: "sheet-2", zoom: 120});
      await session.execute({...write("42"), sheetId: "sheet-2"});
      await session.execute({kind: "sheet.setZoom", sheetId: "sheet-2", zoom: 125});
      await session.undo();
      expect(session.snapshot().workbook.cell("sheet-2", cell)).toBeUndefined();
      expect(session.snapshot().workbook.sheets.map(sheet => session.snapshot().workbook.sheet(sheet.id).zoom)).toEqual([80, 125]);
      await session.undo();
      expect(session.snapshot().workbook.sheets.map(sheet => session.snapshot().workbook.sheet(sheet.id).zoom)).toEqual([80]);
      expect(session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 2});
      await session.redo(); await session.redo();
      expect(session.snapshot().workbook.sheets.map(sheet => session.snapshot().workbook.sheet(sheet.id).zoom)).toEqual([80, 125]);
      expect(session.snapshot().workbook.cell("sheet-2", cell)?.value).toEqual({kind: "number", value: 42});
      expect(session.snapshot().history).toEqual({undoDepth: 2, redoDepth: 0});
    } finally {session.dispose();}
  });
  it("retains rejected-edit feedback id and draft across unchanged and changed zoom", async () => {
    const session = create();
    try {
      await session.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
        ranges: [{start: cell, end: cell}], allowBlank: true, invalidBehavior: "reject", condition: {kind: "boolean"},
      }});
      session.beginEdit("bad"); expect((await session.commitEdit())?.status).toBe("rejected");
      expect(session.snapshot().validationFeedback).toMatchObject({id: 1, kind: "error"});
      for (const [percent, status] of [[100, "unchanged"], [80, "committed"]] as const) {
        expect((await session.execute(zoom(percent))).status).toBe(status);
        expect(session.snapshot().validationFeedback).toMatchObject({id: 1, kind: "error"});
        expect(session.snapshot().editing).toMatchObject({input: "bad", status: "editing"});
        expect(session.snapshot().workbook.cell("sheet-1", cell)).toBeUndefined();
      }
    } finally {session.dispose();}
  });
  it("keeps an open cell edit valid and retains copied data and marquee through zoom", async () => {
    const session = create();
    try {
      await session.execute(write("original")); session.beginEdit(); session.setEditInput("draft");
      await session.execute(zoom(80));
      expect((await session.commitEdit())?.status).toBe("committed");
      expect(session.snapshot().workbook.cell("sheet-1", cell)?.input).toBe("draft");
      expect(session.copySelection().status).toBe("copied");
      const copied = session.snapshot().clipboard;
      await session.execute(zoom(90));
      expect(session.snapshot().clipboard).toBe(copied);
      expect(session.snapshot().clipboardOverlayVisible).toBe(true);
      session.select("sheet-1", createSelection({row: 1, col: 0}));
      expect((await session.pasteClipboard()).status).toBe("committed");
      expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})?.input).toBe("draft");
    } finally {session.dispose();}
  });
  it("advances document revision without history and allows zoom on a protected sheet", async () => {
    const session = create();
    try {
      await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
      const before = session.snapshot();
      expect((await session.execute(zoom(80))).status).toBe("committed");
      expect(session.snapshot().workbook.revision).toBe(2);
      expect(session.snapshot().workbook.document()).not.toEqual(before.workbook.document());
      expect(session.snapshot().workbook.document().sheets["sheet-1"].zoom).toBe(80);
      expect(session.snapshot().history).toEqual({undoDepth: 1, redoDepth: 0});
    } finally {session.dispose();}
  });
  it("rebases named-range, chart panel and autofill drafts across transparent commits only", async () => {
    const session = create();
    try {
      const revision = session.snapshot().workbook.revision;
      await session.execute(zoom(80));
      expect(await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Data", scope: {kind: "workbook"}, reference: "A1"}, revision)).toMatchObject({ok: true});
      expect(Object.keys(session.snapshot().workbook.namedRanges)).toHaveLength(1);
      await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 0,
        anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: "column"}}});
      const editor = createWorkbookChartEditor(session, "object-1"); editor.read();
      try {
        await session.execute(zoom(90));
        expect(await editor.commands.setTitle("object-1", "Forecast")).toBe(true);
        expect(session.snapshot().workbook.object("object-1")?.chart?.title).toBe("Forecast");
        await session.execute(write("7"));
        const fill = getWorkbookAutofillReadModel(session.snapshot());
        expect(fill).not.toBeNull();
        const pendingZoom = session.execute(zoom(120));
        const pendingFill = session.execute({...fill!.command, target: {row: 2, col: 0}});
        await pendingZoom;
        expect((await pendingFill).status).toBe("committed");
        expect(session.snapshot().workbook.cell("sheet-1", {row: 2, col: 0})?.value).toEqual({kind: "number", value: 7});
        expect(await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Stale", scope: {kind: "workbook"}, reference: "A1"}, revision)).toEqual({ok: false, code: "staleRevision"});
        await expect(editor.commands.setTitle("object-1", "Stale")).rejects.toThrow("The workbook changed");
        expect(session.snapshot().workbook.object("object-1")?.chart?.title).toBe("Forecast");
      } finally {editor.dispose();}
    } finally {session.dispose();}
  });
});

it("executes two captured zoom-in descriptors back to back against the latest committed zoom", async () => {
  const session = createWorkbookSession({}, error => {throw error;});
  try {
    const before = session.snapshot(), command = getWorkbookToolbarSheetViewReadModel(before).zoom.zoomIn!;
    const first = session.execute(command), second = session.execute(command);
    expect((await first).status).toBe("committed");
    expect((await second).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1").zoom).toBe(120);
    expect(getWorkbookToolbarSheetViewReadModel(session.snapshot()).zoom.percent).toBe(120);
    expect(session.snapshot().workbook.revision).toBe(before.workbook.revision + 2);
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().workbook.sheets).toHaveLength(1);
  } finally {session.dispose();}
});

it("describes active-sheet zoom limits, clamped steps, reset and arbitrary slider destinations", async () => {
  const session = createWorkbookSession({}, error => {throw error;});
  try {
    expect(getWorkbookToolbarSheetViewReadModel(session.snapshot()).zoom).toEqual({percent: 100,
      zoomIn: {kind: "session.stepZoom", sheetId: "sheet-1", delta: 1}, zoomOut: {kind: "session.stepZoom", sheetId: "sheet-1", delta: -1}, reset: null});
    await session.execute(zoom(400));
    expect(getWorkbookToolbarSheetViewReadModel(session.snapshot()).zoom).toEqual({percent: 400,
      zoomIn: null, zoomOut: {kind: "session.stepZoom", sheetId: "sheet-1", delta: -1}, reset: zoom(100)});
    await session.execute(zoom(10));
    expect(getWorkbookToolbarSheetViewReadModel(session.snapshot()).zoom).toEqual({percent: 10,
      zoomIn: {kind: "session.stepZoom", sheetId: "sheet-1", delta: 1}, zoomOut: null, reset: zoom(100)});
    await session.execute(zoom(395));
    expect((await session.execute(getWorkbookToolbarSheetViewReadModel(session.snapshot()).zoom.zoomIn!)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1").zoom).toBe(400);
    await session.execute(zoom(15));
    expect((await session.execute(getWorkbookToolbarSheetViewReadModel(session.snapshot()).zoom.zoomOut!)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1").zoom).toBe(10);
    const captured = createWorkbookSheetZoomCommand(session.snapshot(), 84.6);
    expect(captured).toEqual(zoom(85));
    await session.createSheet("Second");
    expect(createWorkbookSheetZoomCommand(session.snapshot(), 999)).toEqual({kind: "sheet.setZoom", sheetId: "sheet-2", zoom: 400});
    expect((await session.execute(captured)).status).toBe("committed");
    expect(session.snapshot().workbook.sheets).toHaveLength(2);
    expect(session.snapshot().workbook.sheet("sheet-1").zoom).toBe(85);
    expect(getWorkbookToolbarSheetViewReadModel(session.snapshot()).zoom.percent).toBe(100);
  } finally {session.dispose();}
});
it("clamps repeated relative zoom steps and retains the captured target sheet", async () => {
  const session = createWorkbookSession({}, error => {throw error;});
  try {
    await session.execute(zoom(395));
    const up = getWorkbookToolbarSheetViewReadModel(session.snapshot()).zoom.zoomIn!;
    const first = session.execute(up), second = session.execute(up);
    expect((await first).status).toBe("committed");
    expect((await second).status).toBe("unchanged");
    expect(session.snapshot().workbook.sheet("sheet-1").zoom).toBe(400);
    const down = getWorkbookToolbarSheetViewReadModel(session.snapshot()).zoom.zoomOut!;
    await session.createSheet("Other");
    expect((await session.execute(down)).status).toBe("committed");
    expect(session.snapshot().activeSheetId).toBe("sheet-2");
    expect(session.snapshot().workbook.sheets).toHaveLength(2);
    expect(session.snapshot().workbook.sheet("sheet-1").zoom).toBe(390);
    expect(session.snapshot().workbook.sheet("sheet-2").zoom).toBe(100);
  } finally {session.dispose();}
});
it.each([undefined, 0, 2])("rejects an invalid relative zoom step %s without a commit", async delta => {
  const session = createWorkbookSession({}, error => {throw error;});
  try {
    const before = session.snapshot();
    // @ts-expect-error Exercise untyped command admission.
    expect(await session.execute({kind: "session.stepZoom", sheetId: "sheet-1", delta})).toMatchObject({status: "rejected", code: "invalidZoomStep"});
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual(before.history);
    expect(getWorkbookToolbarSheetViewReadModel(session.snapshot()).zoom.percent).toBe(100);
  } finally {session.dispose();}
});

it.each([
  {kind: "pivot", timing: "before dispatch"}, {kind: "slicer", timing: "before dispatch"},
  {kind: "pivot", timing: "from first publication"}, {kind: "slicer", timing: "from first publication"},
] as const)("keeps queued $kind panel commands valid across zoom $timing", async ({kind, timing}) => {
  const {getWorkbookPivotEditorReadModel} = await import("../workbook-pivot-editor");
  const {getWorkbookSlicerReadModel} = await import("../workbook-slicer");
  const session = createWorkbookSession({rows: 20, cols: 12}, error => {throw error;});
  try {
    await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
    await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 5, col: 5},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
    await session.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Months", zIndex: 0,
      anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
      slicer: {sourceId: "pivot-source-1", fieldId: "month", pivotTableIds: ["pivot-1"]}}});
    const model = getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
    const slicer = getWorkbookSlicerReadModel(session.snapshot(), "object-1")!;
    expect(model.measures).toHaveLength(1); expect(slicer.members).toHaveLength(2);
    const target = model.measures[0].target!;
    const commands = kind === "pivot" ? [
      {...target, patch: {caption: "Revenue"}}, {...target, patch: {displayFormat: "0.00%"}},
    ] : [slicer.members[0].selectCommand!, slicer.members[1].selectCommand!];
    const revision = session.snapshot().workbook.revision;
    let zoomed: ReturnType<typeof session.execute> | undefined;
    const unsubscribe = session.subscribe(snapshot => {
      if (timing === "from first publication" && snapshot.workbook.revision === revision + 1 && !zoomed) zoomed = session.execute(zoom(80));
    });
    if (timing === "before dispatch") zoomed = session.execute(zoom(80));
    const pending = commands.map(command => session.execute(command));
    expect((await Promise.all(pending)).map(outcome => outcome.status)).toEqual(["committed", "committed"]);
    expect((await zoomed)?.status).toBe("committed"); unsubscribe();
    expect(session.snapshot().workbook.sheet("sheet-1").zoom).toBe(80);
    const report = getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
    if (kind === "pivot") {
      expect(report.measures).toHaveLength(1);
      expect(report.measures[0]).toMatchObject({caption: "Revenue"});
      expect(report.report.definition.measures[0].displayFormat).toBe("0.00%");
    } else {
      expect(report.report.definition.filters).toEqual([{id: "pivot-slicer-filter:object-1", kind: "slicerItems", fieldId: "month", slicerId: "object-1", mode: "include", items: ["Feb"]}]);
    }
    expect(session.snapshot().history).toEqual({undoDepth: 5, redoDepth: 0});
  } finally {session.dispose();}
});

it("keeps queued chart presentation drafts valid after zoom without accepting an external edit", async () => {
  const session = createWorkbookSession({}, error => {throw error;});
  try {
    await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 0,
      anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: "column"}}});
    const editor = createWorkbookChartEditor(session, "object-1"); editor.read();
    try {
      await session.execute(zoom(80));
      expect(await Promise.all([editor.commands.setTitle("object-1", "Forecast"), editor.commands.setLegendVisible("object-1", false)])).toEqual([true, true]);
      expect(session.snapshot().workbook.object("object-1")?.chart).toMatchObject({title: "Forecast", showLegend: false});
      expect(session.snapshot().history).toEqual({undoDepth: 3, redoDepth: 0});
      editor.read(); await session.execute(write("external"));
      const stale = [editor.commands.setTitle("object-1", "Stale"), editor.commands.setLegendVisible("object-1", true)];
      expect((await Promise.allSettled(stale)).map(outcome => outcome.status)).toEqual(["rejected", "rejected"]);
      expect(session.snapshot().workbook.object("object-1")?.chart).toMatchObject({title: "Forecast", showLegend: false});
    } finally {editor.dispose();}
  } finally {session.dispose();}
});


it("rebases the shared panel queue after zoom and rejects every queued draft after an ordinary edit", async () => {
  const session = createWorkbookSession({}, error => {throw error;});
  try {
    await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 0,
      anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: "column"}}});
    const revision = session.snapshot().workbook.revision;
    const run = createWorkbookPanelCommandQueue(session);
    const first = {kind: "session.patchChartPresentation" as const, objectId: "object-1", sheetId: "sheet-1", expectedRevision: revision, patch: {title: "Forecast"}};
    const second = {...first, patch: {showLegend: false}};
    await session.execute(zoom(80));
    const outcomes = await Promise.all([run(first, session.execute), run(second, session.execute)]);
    expect(outcomes.map(outcome => outcome.status)).toEqual(["committed", "committed"]);
    expect(session.snapshot().workbook.object("object-1")?.chart).toMatchObject({title: "Forecast", showLegend: false});
    expect(session.snapshot().history).toEqual({undoDepth: 3, redoDepth: 0});
    const current = session.snapshot().workbook.revision;
    await session.execute(write("external"));
    expect((await Promise.all([run({...first, expectedRevision: current}, session.execute),
      run({...second, expectedRevision: current}, session.execute)])).map(outcome => outcome.status)).toEqual(["rejected", "rejected"]);
    expect(session.snapshot().history).toEqual({undoDepth: 4, redoDepth: 0});
    expect(session.snapshot().workbook.object("object-1")?.chart).toMatchObject({title: "Forecast", showLegend: false});
  } finally {session.dispose();}
});

it("retries the same measured undo after a transparent row-height publication", async () => {
  const session = createWorkbookSession({}, error => {throw error;});
  let release!: () => void;
  const held = new Promise<void>(resolve => {release = resolve;});
  let started!: () => void;
  const measuring = new Promise<void>(resolve => {started = resolve;});
  let hold = true;
  const heights = {updates: [{sheetId: "sheet-1", writes: [{index: 0, size: 48}]}],
    automaticRows: [{sheetId: "sheet-1", row: 0, baseSize: null, size: 48}]};
  try {
    await session.execute(write("42")); await session.execute(zoom(80));
    session.attachRowHeightResolver(async input => {
      if (hold && !input.candidate.cell("sheet-1", cell)) {started(); await held;}
      return heights;
    });
    const pending = session.undo(); await measuring;
    hold = false;
    expect((await session.refreshRowHeights().result).status).toBe("committed");
    release();
    expect((await pending)?.status).toBe("committed");
    expect(session.snapshot().workbook.cell("sheet-1", cell)).toBeUndefined();
    expect(session.snapshot().workbook.sheet("sheet-1").zoom).toBe(80);
    expect(session.snapshot().workbook.sheet("sheet-1").rowHeights).toEqual({0: 48});
    expect(session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 1});
    expect(session.snapshot().workbook.revision).toBe(4);
  } finally {release(); session.dispose();}
});

async function pivotQueueFixture() {
  const {synchronousPivotComputationExecutor} = await import("@msheet/pivot");
  const gate = {hold: false, releases: [] as (() => void)[]};
  const session = createWorkbookSession({rows: 20, cols: 12, pivotComputationExecutor: {execute(input, options) {
    const execution = synchronousPivotComputationExecutor.execute(input, options);
    const held = gate.hold ? new Promise<void>(resolve => gate.releases.push(resolve)) : Promise.resolve();
    return {...execution, result: Promise.all([execution.result, held]).then(([result]) => result)};
  }}}, error => {throw error;});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 5, col: 5},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  expect(session.snapshot().workbook.pivotReports()).toHaveLength(1);
  return {session, gate, run: createWorkbookPanelCommandQueue(session)};
}
it("rejects a queued rename after an external edit during held pivot refresh", async () => {
  const {session, gate, run} = await pivotQueueFixture();
  try {
    const target = {pivotId: "pivot-1", sheetId: "sheet-1", expectedRevision: session.snapshot().workbook.revision};
    gate.hold = true;
    const refresh = run({...target, kind: "session.refreshPivot" as const}, session.execute);
    const rename = run({...target, kind: "session.renamePivot" as const, name: "Queued"}, session.execute);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    expect((await session.execute({...target, kind: "session.renamePivot", name: "External"})).status).toBe("committed");
    gate.hold = false; gate.releases[0]();
    expect((await refresh).status).toBe("committed");
    expect(await rename).toMatchObject({status: "rejected", code: "staleRevision"});
    expect(session.snapshot().workbook.pivotReports()).toHaveLength(1);
    expect(session.snapshot().workbook.pivotReports()[0].name).toBe("External");
    expect(session.snapshot().history).toEqual({undoDepth: 4, redoDepth: 0});
  } finally {gate.hold = false; gate.releases.forEach(release => release()); session.dispose();}
});
it("commits rename and caption drafts captured at different transparent revisions", async () => {
  const {session, gate, run} = await pivotQueueFixture();
  try {
    const rename = {kind: "session.renamePivot" as const, pivotId: "pivot-1", sheetId: "sheet-1", expectedRevision: session.snapshot().workbook.revision, name: "Forecast"};
    await session.execute(zoom(80));
    const caption = {kind: "session.patchPivotMeasure" as const, pivotId: "pivot-1", sheetId: "sheet-1", measureId: "sales", expectedRevision: session.snapshot().workbook.revision, patch: {caption: "Revenue"}};
    await session.execute(zoom(90));
    expect((await Promise.all([run(rename, session.execute), run(caption, session.execute)])).map(outcome => outcome.status)).toEqual(["committed", "committed"]);
    const reports = session.snapshot().workbook.pivotReports();
    expect(reports).toHaveLength(1); expect(reports[0].name).toBe("Forecast");
    expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.measures).toHaveLength(1);
    expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.measures[0].caption).toBe("Revenue");
    expect(session.snapshot().history).toEqual({undoDepth: 4, redoDepth: 0});
  } finally {gate.releases.forEach(release => release()); session.dispose();}
});


it.each(["paste", "insert"] as const)("moves a cut and its dependent across zoom with %s and rejects ordinary edits", async mode => {
  const {getWorkbookInsertCutReadModel} = await import("../workbook-clipboard");
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    await session.pasteText("3\t=A1*2"); session.goTo("A1");
    expect(session.cutSelection().status).toBe("cut");
    await session.execute(zoom(80)); session.goTo("A3");
    expect(session.snapshot().clipboardOverlayVisible).toBe(true);
    const options = getWorkbookInsertCutReadModel(session.snapshot()).options;
    expect(options).toHaveLength(2); expect(options.map(option => option.enabled)).toEqual([true, true]);
    expect((await (mode === "paste" ? session.pasteClipboard() : session.execute({kind: "session.insertCutCells", shift: "down"}))).status).toBe("committed");
    expect(session.snapshot().workbook.cell("sheet-1", cell)).toBeUndefined();
    expect(session.snapshot().workbook.cell("sheet-1", {row: 2, col: 0})?.value).toEqual({kind: "number", value: 3});
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})).toMatchObject({input: "=A3*2", value: {kind: "number", value: 6}});
    expect(session.snapshot().clipboard).toBeNull();
    session.goTo("A3"); session.cutSelection();
    await session.execute(write("ordinary")); await session.execute(zoom(90)); session.goTo("A5");
    expect(getWorkbookInsertCutReadModel(session.snapshot()).options.map(option => option.enabled)).toEqual([false, false]);
    expect(await session.pasteClipboard()).toMatchObject({status: "rejected", code: "staleCutSource"});
    expect(session.snapshot().workbook.cell("sheet-1", {row: 2, col: 0})?.value).toEqual({kind: "number", value: 3});
  } finally {session.dispose();}
});

it.each(["clear", "write", "authored conflict"] as const)("retains zoom during paused background %s with authored stale guards", async variant => {
  let hold = false;
  const releases: (() => void)[] = [];
  const runtime = createWorkbookRuntime({rows: 512, cols: 3,
    preparationScheduler: () => hold ? new Promise<void>(resolve => releases.push(resolve)) : Promise.resolve()}, error => {throw error;});
  const history = new WorkbookHistoryTimeline(runtime, error => {throw error;});
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 256}, (_, row) => ({row, col: 0, input: `=${row + 1}*2`}))});
    await runtime.execute(zoom(80));
    expect(history.snapshot()).toEqual({undoDepth: 1, redoDepth: 0});
    hold = true;
    const pending = runtime.execute(variant === "clear"
      ? {kind: "cells.clearContent", sheetId: "sheet-1", ranges: [{start: cell, end: {row: 511, col: 0}}]}
      : {kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 400}, (_, row) => ({row, col: 1, input: `=A${row + 1}+1`}))});
    await vi.waitFor(() => expect(releases).toHaveLength(1));
    expect((await runtime.execute(zoom(90))).status).toBe("committed");
    if (variant === "authored conflict") {
      hold = false;
      expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 2, input: "17"}]})).status).toBe("committed");
    }
    hold = false; releases.splice(0).forEach(release => release());
    const outcome = await pending;
    if (variant === "authored conflict") {
      expect(outcome).toMatchObject({status: "rejected", code: "stale"});
      expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 2})?.value).toEqual({kind: "number", value: 17});
      expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 1})).toBeUndefined();
    } else {
      expect(outcome.status).toBe("committed");
      if (variant === "clear") expect(runtime.snapshot().cells("sheet-1", {start: cell, end: {row: 511, col: 0}})).toEqual([]);
      else {
        expect(runtime.snapshot().cells("sheet-1", {start: {row: 0, col: 1}, end: {row: 511, col: 1}})).toHaveLength(400);
        expect(runtime.snapshot().cell("sheet-1", {row: 255, col: 1})?.value).toEqual({kind: "number", value: 513});
        expect(runtime.snapshot().cell("sheet-1", {row: 399, col: 1})?.value).toEqual({kind: "number", value: 1});
      }
    }
    expect(runtime.snapshot().sheet("sheet-1").zoom).toBe(90);
    expect(history.snapshot()).toEqual({undoDepth: 2, redoDepth: 0});
  } finally {hold = false; releases.forEach(release => release()); history.dispose(); runtime.dispose();}
});

it("retains the write, automatically refreshed report and zoom during held pivot calculation", async () => {
  const {synchronousPivotComputationExecutor} = await import("@msheet/pivot");
  const gate = {hold: false, releases: [] as (() => void)[]};
  const runtime = createWorkbookRuntime({rows: 20, cols: 12, pivotComputationExecutor: {execute(input, options) {
    const execution = synchronousPivotComputationExecutor.execute(input, options);
    const held = gate.hold ? new Promise<void>(resolve => gate.releases.push(resolve)) : Promise.resolve();
    return {...execution, result: Promise.all([execution.result, held]).then(([result]) => result)};
  }}}, error => {throw error;});
  const history = new WorkbookHistoryTimeline(runtime, error => {throw error;});
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "Month"}, {row: 0, col: 1, input: "Sales"},
      {row: 1, col: 0, input: "Jan"}, {row: 1, col: 1, input: "10"},
      {row: 2, col: 0, input: "Feb"}, {row: 2, col: 1, input: "20"},
    ]});
    await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 5, col: 5},
      source: {kind: "range", sheetId: "sheet-1", range: {start: cell, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "onSourceChange"},
      definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
    await runtime.execute(zoom(80)); gate.hold = true;
    const pending = runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "30"}]});
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    expect((await runtime.execute(zoom(90))).status).toBe("committed");
    gate.hold = false; gate.releases[0]();
    expect((await pending).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 30});
    expect(runtime.snapshot().cell("sheet-1", {row: 6, col: 6})?.value).toEqual({kind: "number", value: 30});
    expect(runtime.snapshot().pivotReports()).toHaveLength(1);
    expect(runtime.snapshot().sheet("sheet-1").zoom).toBe(90);
    expect(history.snapshot()).toEqual({undoDepth: 3, redoDepth: 0});
  } finally {gate.hold = false; gate.releases.forEach(release => release()); history.dispose(); runtime.dispose();}
});

it("keeps a refresh and queued rename contiguous when zoom publishes during the held refresh", async () => {
  const {session, gate, run} = await pivotQueueFixture();
  try {
    const target = {pivotId: "pivot-1", sheetId: "sheet-1", expectedRevision: session.snapshot().workbook.revision};
    gate.hold = true;
    const refresh = run({...target, kind: "session.refreshPivot" as const}, session.execute);
    const rename = run({...target, kind: "session.renamePivot" as const, name: "Forecast"}, session.execute);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    await session.execute(zoom(80)); gate.hold = false; gate.releases[0]();
    expect((await Promise.all([refresh, rename])).map(outcome => outcome.status)).toEqual(["committed", "committed"]);
    expect(session.snapshot().workbook.pivotReports()).toHaveLength(1);
    expect(session.snapshot().workbook.pivotReports()[0].name).toBe("Forecast");
    expect(session.snapshot().workbook.sheet("sheet-1").zoom).toBe(80);
    expect(session.snapshot().history).toEqual({undoDepth: 4, redoDepth: 0});
  } finally {gate.hold = false; gate.releases.forEach(release => release()); session.dispose();}
});

it("rejects measured undo after an ordinary background refresh and retains the refreshed report", async () => {
  const {session, gate} = await pivotQueueFixture();
  let release!: () => void, started!: () => void;
  const held = new Promise<void>(resolve => {release = resolve;});
  const measuring = new Promise<void>(resolve => {started = resolve;});
  try {
    await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "30"}]});
    await session.execute(zoom(80));
    session.attachRowHeightResolver(async input => {
      if (!input.command) {started(); await held;}
      return {updates: [], automaticRows: []};
    });
    gate.hold = true;
    const refresh = session.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    const undo = session.undo(); await measuring;
    gate.hold = false; gate.releases[0]();
    expect((await refresh).status).toBe("committed");
    release();
    expect(await undo).toMatchObject({status: "rejected", code: "stale"});
    expect(session.snapshot().workbook.pivotReports()).toHaveLength(1);
    expect(session.snapshot().workbook.cell("sheet-1", {row: 6, col: 6})?.value).toEqual({kind: "number", value: 30});
    expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 30});
    expect(session.snapshot().workbook.sheet("sheet-1").zoom).toBe(80);
    expect(session.snapshot().history).toEqual({undoDepth: 4, redoDepth: 0});
  } finally {release(); gate.releases.forEach(release => release()); session.dispose();}
});
