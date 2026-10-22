import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookChartSeriesReadModel} from "../workbook-chart-series-read-model";
import type {ChartDefinition} from "@msheet/workbook-runtime";
const sheetId = "sheet-1", objectId = "object-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
async function fixture(chart: ChartDefinition["chart"] = {}) {
  const session = createWorkbookSession({rows: 30, cols: 15}, () => {});
  await session.pasteText("Month\tSales\tCosts\nJan\t10\t5\nFeb\t\t8\nMar\t30\t9");
  expect((await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {source: {kind: "range", sheetId, orientation: "columns", areas: [range(0, 0, 1, 2), range(3, 0, 3, 2)]}, ...chart}}})).status).toBe("committed");
  return session;
}
it("retains hidden and dormant series, exact split references and executable revision-bound commands", async () => {
  const session = await fixture({type: "pie", dataOptions: {includeHiddenColumns: false}, seriesStyles: [{}, {color: "#112233"}]});
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 2, hidden: true}]});
  const snapshot = session.snapshot(), before = snapshot.workbook.document(), model = getWorkbookChartSeriesReadModel(snapshot, objectId)!;
  expect(model.readError).toBeNull(); expect(model.canAddSeries).toBe(false);
  expect(model.items.map(item => [item.index, item.name])).toEqual([[0, "Sales"], [1, "Costs"]]);
  expect(model.items[1]).toMatchObject({color: "#112233", target: {kind: "series", index: 1},
    valuesSource: {sheetId, areas: [range(1, 2), range(3, 2)]}, nameSource: {sheetId, cell: {row: 0, col: 2}}});
  expect(getWorkbookChartSeriesReadModel(snapshot, objectId)).toBe(model);
  expect(Object.isFrozen(model.items[1].valuesSource)).toBe(true); expect(session.snapshot()).toBe(snapshot);
  expect((await session.execute(model.items[1].moveEarlierCommand!)).status).toBe("committed");
  expect(getWorkbookChartSeriesReadModel(session.snapshot(), objectId)!.items[0]).toMatchObject({name: "Costs", color: "#112233"});
  expect(await session.execute(model.items[0].removeCommand!)).toMatchObject({status: "rejected", code: "staleRevision"});
  expect(model.items[0].name).toBe("Sales"); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  session.dispose();
});
it("represents an implicit Bubble as one logical editable series with all raw roles", async () => {
  const session = await fixture({type: "bubble", source: {kind: "range", sheetId, orientation: "columns", range: range(1, 0, 3, 2)}});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 1, col: 0, input: "1"}, {row: 2, col: 0, input: "2"}, {row: 3, col: 0, input: "3"}]});
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: true}]});
  const model = getWorkbookChartSeriesReadModel(session.snapshot(), objectId)!;
  expect(model.items).toHaveLength(1);
  expect(model.items[0]).toMatchObject({index: 1, target: {kind: "series", index: 1},
    valuesSource: {sheetId, range: range(1, 1, 3, 1)}, xValuesSource: {sheetId, range: range(1, 0, 3, 0)},
    bubbleSizeSource: {sheetId, range: range(1, 2, 3, 2)}, removeCommand: null, moveEarlierCommand: null, moveLaterCommand: null});
  // Nothing to reset on an implicit Bubble: the session reports unchanged instead of materializing series.
  expect((await session.execute(model.items[0].resetPresentationCommand!)).status).toBe("unchanged"); session.dispose();
});
it("keeps authored roles and source indexes separate after series reorder", async () => {
  const session = await fixture({series: [{sourceLine: {sheetId, areas: [range(1, 2), range(3, 2)]}, name: "Custom", color: "#abcdef", valuesSource: {sheetId, range: range(1, 1)}},
    {valuesSource: {sheetId, areas: [range(1, 1), range(3, 1)]}}]});
  const model = getWorkbookChartSeriesReadModel(session.snapshot(), objectId)!;
  expect(model.items[0]).toMatchObject({index: 0, name: "Custom", authored: {sourceLine: {sheetId, areas: [range(1, 2), range(3, 2)]}}, valuesSource: {sheetId, areas: [range(1, 2), range(3, 2)]}});
  expect(model.items[1].valuesSource).toEqual({sheetId, areas: [range(1, 1), range(3, 1)]});
  expect(model.items[1].authored.color).toBeUndefined();
  session.beginEdit("draft");
  expect(getWorkbookChartSeriesReadModel(session.snapshot(), objectId)).toMatchObject({enabled: false, canEditSources: false, canAddSeries: false});
  expect(getWorkbookChartSeriesReadModel(session.snapshot(), objectId)!.items).toHaveLength(2);
  expect(getWorkbookChartSeriesReadModel(session.snapshot(), objectId)!.items.every(item => !item.target && !item.removeCommand && !item.resetPresentationCommand)).toBe(true);
  session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false}}});
  expect(getWorkbookChartSeriesReadModel(session.snapshot(), objectId)?.enabled).toBe(false); session.dispose();
});
it("uses semantic Pivot targets and locks source and structural edits", async () => {
  const session = await fixture();
  await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 8},
    source: {kind: "range", sheetId, range: range(0, 0, 3, 2), fieldIds: ["month", "sales", "costs"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [
      {id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"},
      {id: "costs", sourceFieldId: "costs", caption: "Costs", summarizeBy: "sum"}]}});
  await session.execute({kind: "session.setChartSource", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision,
    source: {kind: "pivotTableResult", pivotTableId: "pivot-1", orientation: "columns"}});
  expect((await session.execute({kind: "chart.update", objectId, definition: {sheetId, name: "Pivot", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "pivot-1", orientation: "columns"},
      seriesStyles: [{}, {fill: {color: "#123456"}, line: {width: 3}}]}}})).status).toBe("committed");
  const model = getWorkbookChartSeriesReadModel(session.snapshot(), objectId)!;
  expect(model.items).toHaveLength(2); expect(model.canAddSeries).toBe(false); expect(model.canEditSources).toBe(false);
  expect(model.items.every(item => item.target?.kind === "pivot" && !item.removeCommand && !item.moveEarlierCommand && !item.moveLaterCommand)).toBe(true);
  expect(model.items.map(item => item.color)[0]).not.toBe(model.items[1].color);
  expect(model.items[1]).toMatchObject({color: "#123456", style: {fill: {color: "#123456"}, line: {width: 3}}});
  expect((await session.execute(model.items[1].resetPresentationCommand!)).status).toBe("committed");
  // Reset clears the legacy style it showed.
  expect(getWorkbookChartSeriesReadModel(session.snapshot(), objectId)!.items.map(item => [item.color, item.style]))
    .toEqual([["#4285f4", {}], ["#34a853", {}]]);
  session.dispose();
});
it("contains bounded read failures without publishing or losing object deletion", async () => {
  const session = createWorkbookSession({rows: 1000, cols: 10, calculationLimits: {maxCellReads: 50}}, () => {});
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Large", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {source: {kind: "range", sheetId, orientation: "columns", range: range(0, 0, 999, 2)}}}});
  const snapshot = session.snapshot(), model = getWorkbookChartSeriesReadModel(snapshot, objectId)!;
  expect(model).toMatchObject({enabled: false, items: [], canAddSeries: false}); expect(model.readError).toBeTruthy();
  expect(session.snapshot()).toBe(snapshot);
  await session.execute({kind: "chart.delete", objectIds: [objectId]}); expect(getWorkbookChartSeriesReadModel(session.snapshot(), objectId)).toBeNull(); session.dispose();
});
