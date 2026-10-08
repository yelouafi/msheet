import { expect, it } from "vitest";
import { createWorkbookRuntime } from "../index";

it("requires a valid local worksheet range and returns no owner for ordinary cells", () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), snapshot = runtime.snapshot();
  const range = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};
  expect(snapshot.pivotResultForRange("sheet-1", range)).toBeNull();
  expect(snapshot.pivotReports()).toEqual([]);
  expect(() => snapshot.pivotResultForRange("missing", range)).toThrow("does not exist");
  expect(() => snapshot.pivotResultForRange("sheet-1", {...range, sheet: "Sheet1"})).toThrow("local");
  expect(() => snapshot.pivotResultForRange("sheet-1", {...range, end: {row: 10, col: 0}})).toThrow("outside");
  expect(runtime.snapshot()).toBe(snapshot);
});
it("reads retained report metadata without cells, publication, or live placement aliases", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 15}, () => {}), sheetId = "sheet-1";
  await runtime.execute({kind: "cells.write", sheetId, writes: [["Month", "Sales"], ["Jan", "10"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const snapshot = runtime.snapshot(), before = snapshot.document(), reports = snapshot.pivotReports();
  expect(reports).toHaveLength(1);
  expect(reports[0].sourceId).toBe("pivot-source-1");
  expect(reports[0]).toMatchObject({id: "pivot-1", name: "Report", sheetId, range: {start: {row: 5, col: 5}}});
  expect(Object.keys(reports[0]).sort()).toEqual(["anchor", "id", "name", "range", "sheetId", "sourceId"]);
  expect(Object.isFrozen(reports[0].range?.start)).toBe(true);
  expect(snapshot.pivotResultForRange(sheetId, reports[0].range!)).toEqual({kind: "pivotTableResult", pivotTableId: "pivot-1"});
  expect(runtime.snapshot()).toBe(snapshot); expect(snapshot.document()).toEqual(before);
  await runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId, anchor: {row: 10, col: 5}}]});
  expect(runtime.snapshot().pivotReports()[0].range?.start.row).toBe(10);
  expect(snapshot.pivotReports()).toEqual(reports);
});
