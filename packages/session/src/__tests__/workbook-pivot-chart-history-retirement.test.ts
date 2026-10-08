import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {synchronousPivotComputationExecutor, type PivotComputationExecutor} from "@msheet/pivot";
import {createWorkbookSession} from "../runtime";

it.each(["undo", "redo"] as const)("%s of the unrelated chart cancels pending Pivot totals and preserves chart history", async historyOperation => {
  const host = {hold: false, cancellations: 0, releases: [] as (() => void)[], results: [] as Promise<unknown>[]};
  const executor: PivotComputationExecutor = {execute(input, options) {
    const execution = synchronousPivotComputationExecutor.execute(input, options);
    const gate = host.hold ? new Promise<void>(resolve => host.releases.push(resolve)) : Promise.resolve();
    const result = Promise.all([execution.result, gate]).then(([output]) => output);
    if (host.hold) host.results.push(result);
    return {result, get allocatedCells() {return execution.allocatedCells;}, cancel() {host.cancellations++; execution.cancel();}};
  }};
  const s = createWorkbookSession({rows: 20, cols: 10, pivotComputationExecutor: executor}, error => {throw error;});
  try {
    await s.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30");
    await s.execute({kind: "sheet.create", name: "Report"});
    expect(await s.execute({kind: "pivot.create", sheetId: "sheet-2", name: "Report", anchor: {row: 0, col: 0},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["region", "units", "sales"], refreshPolicy: "onSourceChange"},
      definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], grandTotalMode: "rowsAndColumns", measures: [
        {id: "units", sourceFieldId: "units", caption: "Sum of Units", summarizeBy: "sum"},
        {id: "sales", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"},
      ]}})).toMatchObject({status: "committed"});
    const baseline = s.snapshot().workbook.document();
    expect(await s.execute({kind: "chart.create", definition: {sheetId: "sheet-2", name: "Unrelated chart", zIndex: 1,
      anchor: {cell: {row: 0, col: 0}, offsetX: 12, offsetY: 12, width: 420, height: 260}, chart: {type: "column"}}}))
      .toMatchObject({status: "committed"});
    const chartCreated = s.snapshot().workbook.document();
    if (historyOperation === "redo") {
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(baseline);
    }
    host.hold = true;
    const patch = () => s.execute({kind: "session.patchPivotPresentation", pivotId: "pivot-1", sheetId: "sheet-2",
      expectedRevision: s.snapshot().workbook.revision, patch: {grandTotalMode: "off"}});
    const pending = patch();
    await vi.waitFor(() => expect(host.releases).toHaveLength(1));
    expect(await s[historyOperation]()).toMatchObject({status: "committed"});
    expect(await pending).toMatchObject({status: "rejected", code: "canceled"});
    expect(host.cancellations).toBe(1);
    const afterHistory = s.snapshot();
    expect(afterHistory.workbook.document()).toEqual(historyOperation === "undo" ? baseline : chartCreated);
    expect(afterHistory.workbook.object("object-1") !== undefined).toBe(historyOperation === "redo");
    expect(afterHistory.workbook.pivotEditor("pivot-1")?.report.definition.grandTotalMode).toBe("rowsAndColumns");
    host.hold = false; host.releases[0](); await host.results[0];
    expect(s.snapshot().workbook.document()).toEqual(afterHistory.workbook.document());
    expect(s.snapshot().history).toEqual(afterHistory.history); expect(s.snapshot().pendingCommandCount).toBe(0);
    expect(await patch()).toMatchObject({status: "committed"});
    const changed = s.snapshot();
    expect(changed.workbook.pivotEditor("pivot-1")?.report.definition.grandTotalMode).toBe("off");
    expect(changed.workbook.object("object-1")).toEqual(afterHistory.workbook.object("object-1"));
    expect(changed.history.undoDepth).toBe(afterHistory.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(afterHistory.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(changed.workbook.document());
  } finally {for (const release of host.releases) release(); s.dispose();}
});
