import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookChartInsertionReadModel} from "../workbook-chart-insertion";
import {getWorkbookPivotChartInsertionReadModel} from "../workbook-pivot-chart-insertion";
import {getWorkbookSlicerInsertionReadModel} from "../workbook-slicer-insertion";
const sheetId = "sheet-1", anchor = {cell: {row: 8, col: 4}, offsetX: 0, offsetY: 0, width: 320, height: 180};
it("disables all automatic object insertions at the stacking limit and recovers without consuming an ID", async () => {
  const source = createWorkbookSession({rows: 60, cols: 16}, () => {});
  let document;
  try {
    expect((await source.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"}]})).status).toBe("committed");
    expect((await source.execute({kind: "pivot.create", sheetId, name: "Report", anchor: {row: 20, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"]},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    expect((await source.execute({kind: "chart.create", definition: {sheetId, name: "At limit", zIndex: Number.MAX_SAFE_INTEGER, anchor, chart: {type: "column"}}})).status).toBe("committed");
    document = JSON.parse(JSON.stringify(source.snapshot().workbook.document()));
  } finally {source.dispose();}
  const loaded = loadWorkbookSession(document, {}, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  const session = loaded.session;
  try {
    const before = session.snapshot().workbook.document();
    expect(getWorkbookChartInsertionReadModel(session.snapshot()).enabled).toBe(false);
    expect(getWorkbookPivotChartInsertionReadModel(session.snapshot(), "pivot-1").enabled).toBe(false);
    expect(getWorkbookSlicerInsertionReadModel(session.snapshot(), "pivot-1").enabled).toBe(false);
    for (const command of [
      {kind: "object.duplicate", objectId: "object-1"},
      {kind: "chart.update", objectId: "object-1", definition: {sheetId, name: "At limit", zIndex: Number.MAX_SAFE_INTEGER + 1, anchor, chart: {type: "column"}}},
      {kind: "chart.create", definition: {sheetId, name: "Overflow", zIndex: Number.MAX_SAFE_INTEGER + 1, anchor, chart: {type: "column"}}},
    ] as const) {
      expect((await session.execute(command)).status).toBe("rejected");
      expect(session.snapshot().workbook.document()).toEqual(before);
    }
    expect((await session.execute({kind: "chart.delete", objectIds: ["object-1"]})).status).toBe("committed");
    const model = getWorkbookChartInsertionReadModel(session.snapshot());
    expect(model.enabled).toBe(true);
    expect(getWorkbookPivotChartInsertionReadModel(session.snapshot(), "pivot-1").enabled).toBe(true);
    expect(getWorkbookSlicerInsertionReadModel(session.snapshot(), "pivot-1").enabled).toBe(true);
    if (!model.enabled) throw new Error("Expected recovered insertion");
    expect((await session.execute({kind: "session.insertChart", expectedRevision: model.expectedRevision, definition: {...model.definition, anchor}})).status).toBe("committed");
    expect(session.snapshot().workbook.object("object-2")).toMatchObject({zIndex: 1});
    const saved = session.snapshot().workbook.document(), restored = loadWorkbookSession(JSON.parse(JSON.stringify(saved)), {}, () => {});
    expect(restored.status).toBe("loaded");
    if (restored.status === "loaded") {expect(restored.session.snapshot().workbook.document()).toEqual(saved); restored.session.dispose();}
  } finally {session.dispose();}
});
