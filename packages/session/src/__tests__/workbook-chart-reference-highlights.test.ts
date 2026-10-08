import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookReferenceHighlightsReadModel} from "../workbook-reference-highlights";
const sheetId = "sheet-1", objectId = "object-1";
async function fixture() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20\nMar\t30");
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {source: {kind: "range", sheetId, orientation: "columns",
      areas: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}, {start: {row: 3, col: 0}, end: {row: 3, col: 1}}]}}}});
  return session;
}
it("derives exact solid source highlights without filling excluded rows or publishing workbook changes", async () => {
  const session = await fixture(), before = session.snapshot();
  const listener = vi.fn(), unsubscribe = session.subscribe(listener);
  session.setChartReference({objectId}); session.setChartReference({objectId});
  expect(listener).toHaveBeenCalledTimes(1); unsubscribe();
  const snapshot = session.snapshot(), model = getWorkbookReferenceHighlightsReadModel(snapshot);
  expect(snapshot.workbook).toBe(before.workbook); expect(snapshot.history).toBe(before.history);
  expect(model.status).toBe("available");
  if (model.status !== "available") throw Error("Expected highlights");
  expect(model.refs.map(ref => ref.label)).toEqual(["A2", "A4", "B1", "B2", "B4"]);
  expect(model.refs.every(ref => "lineStyle" in ref && ref.lineStyle === "solid")).toBe(true);
  expect(model.refs.some(ref => ref.cells.some(cell => cell.row === 2))).toBe(false);
  await session.createSheet("Other");
  expect(getWorkbookReferenceHighlightsReadModel(session.snapshot())).toEqual(model);
  session.setChartReference(null); expect(getWorkbookReferenceHighlightsReadModel(session.snapshot()).status).toBe("inactive");
  expect(getWorkbookReferenceHighlightsReadModel(snapshot)).toEqual(model); session.dispose();
});
it("owns draft references across navigation and prioritizes cell editing", async () => {
  const session = await fixture();
  const draft = {sheetId, text: "B2,B4", target: {kind: "values" as const, seriesPosition: 0}};
  session.setChartReference({objectId, draft}); draft.text = "B3";
  const snapshot = session.snapshot(), model = getWorkbookReferenceHighlightsReadModel(snapshot);
  expect(model).toMatchObject({status: "available", refs: [
    {label: "B2", lineStyle: "dashed", suppressSelectionOverlay: true}, {label: "B4", lineStyle: "dashed", suppressSelectionOverlay: true}]});
  session.beginEdit("=C3"); expect(getWorkbookReferenceHighlightsReadModel(session.snapshot())).toMatchObject({refs: [{label: "C3"}]});
  session.cancelEdit(); expect(getWorkbookReferenceHighlightsReadModel(session.snapshot())).toEqual(model);
  session.setChartReference({objectId, draft: {...draft, text: "A1,,A4"}});
  expect(getWorkbookReferenceHighlightsReadModel(session.snapshot())).toEqual({status: "available", refs: []});
  const before = session.snapshot();
  expect(() => session.setChartReference({objectId, draft: {...draft, target: {kind: "values", seriesPosition: -1}}})).toThrow();
  expect(session.snapshot()).toBe(before);
  await session.execute({kind: "chart.delete", objectIds: [objectId]});
  expect(getWorkbookReferenceHighlightsReadModel(session.snapshot()).status).toBe("inactive");
  expect(getWorkbookReferenceHighlightsReadModel(snapshot)).toEqual(model); session.dispose();
});
it("retains each worksheet of a cross-sheet named source", async () => {
  const session = await fixture();
  await session.createSheet("Other");
  await session.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "Apr"}, {row: 0, col: 1, input: "40"}]});
  await session.execute({kind: "name.setFormula", name: "Split", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=('Sheet1'!$A$1:$B$2,'Other'!$A$1:$B$1)"});
  await session.execute({kind: "session.setChartSource", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision,
    source: {kind: "namedRange", name: "Split", orientation: "columns"}});
  session.setChartReference({objectId});
  const model = getWorkbookReferenceHighlightsReadModel(session.snapshot());
  expect(model).toMatchObject({status: "available"});
  if (model.status !== "available") throw Error("Expected highlights");
  expect(model.refs).toEqual(expect.arrayContaining([expect.objectContaining({sheet: "Sheet1", label: "A1:B2"}), expect.objectContaining({sheet: "Other", label: "A1:B1"})]));
  session.dispose();
});
it("keeps source picking compact when chart data exceeds its read budget", async () => {
  const session = createWorkbookSession({rows: 1000, cols: 10, calculationLimits: {maxCellReads: 50}}, () => {});
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Large", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {source: {kind: "range", sheetId, orientation: "columns",
      range: {start: {row: 0, col: 0}, end: {row: 999, col: 1}}}}}});
  session.setChartReference({objectId});
  expect(getWorkbookReferenceHighlightsReadModel(session.snapshot())).toEqual({status: "unavailable"});
  const workbook = session.snapshot().workbook;
  session.setChartReference({objectId, draft: {sheetId, text: "A1:B1000", target: {kind: "source"}}});
  expect(getWorkbookReferenceHighlightsReadModel(session.snapshot())).toMatchObject({status: "available", refs: [
    {cells: [{row: 0, col: 0}, {row: 999, col: 1}], lineStyle: "dashed", suppressSelectionOverlay: true}]});
  expect(session.snapshot().workbook).toBe(workbook); session.dispose();
});
