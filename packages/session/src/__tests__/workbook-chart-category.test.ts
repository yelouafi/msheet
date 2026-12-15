import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookChartCategoryReadModel} from "../workbook-chart-category";
const sheetId = "sheet-1", objectId = "object-1";
async function fixture() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20\nMar\t30");
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: "pie", title: "Keep",
      source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}},
      dataOptions: {includeHiddenRows: false}, categoryStyles: [{sourceLine: {sheetId, range: {start: {row: 2, col: 0}, end: {row: 2, col: 1}}}, fill: {color: "#112233"}, line: {width: 2}}], style: {palette: ["#ff0000", "#00ff00", "#0000ff"]}}}});
  return session;
}
const command = (session: ReturnType<typeof createWorkbookSession>, categoryIndex: number, color: string | null) =>
  ({kind: "session.setChartCategoryColor" as const, sheetId, objectId, expectedRevision: session.snapshot().workbook.revision, categoryIndex, color});
it("edits a hidden category by its retained index, preserves other styling, and restores exact history", async () => {
  const session = await fixture();
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: true}]});
  const snapshot = session.snapshot(), before = snapshot.workbook.document(), model = getWorkbookChartCategoryReadModel(snapshot, objectId)!;
  expect(getWorkbookChartCategoryReadModel(snapshot, objectId)).toBe(model);
  expect(model.items.map(item => [item.index, item.name, item.color])).toEqual([[0, "Jan", "#ff0000"], [1, "Feb", "#112233"], [2, "Mar", "#0000ff"]]);
  expect(snapshot.workbook.chartData(objectId)!.categories.map(category => category.index)).toEqual([0, 2]);
  expect((await session.execute(command(session, 1, "#ABCDEF"))).status).toBe("committed");
  const colored = getWorkbookChartCategoryReadModel(session.snapshot(), objectId)!;
  expect(colored.items[1].color).toBe("#abcdef"); expect(model.items[1].color).toBe("#112233");
  const object = session.snapshot().workbook.object(objectId)!;
  expect(object).toMatchObject({name: "Pie", anchor: before.sheetObjects[objectId].anchor,
    chart: {title: "Keep", categoryStyles: [{sourceLine: {sheetId, range: {start: {row: 2, col: 0}, end: {row: 2, col: 1}}}, fill: {color: "#112233"}, line: {width: 2}, color: "#abcdef"}]}});
  expect((await session.execute(colored.items[1].resetColorCommand!)).status).toBe("committed");
  expect(getWorkbookChartCategoryReadModel(session.snapshot(), objectId)!.items[1].color).toBe("#112233");
  await session.undo(); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("rejects invalid, stale, editing, protected and non-circular color changes atomically", async () => {
  const session = await fixture();
  for (const [index, color] of [[99, "#abcdef"], [-1, "#abcdef"], [0, "invalid"]] as const) {
    const before = session.snapshot().workbook;
    expect((await session.execute(command(session, index, color))).status).toBe("rejected"); expect(session.snapshot().workbook).toBe(before);
  }
  const stale = command(session, 0, "#abcdef"); await session.execute(command(session, 1, "#fedcba"));
  expect(await session.execute(stale)).toMatchObject({status: "rejected", code: "staleRevision"});
  const editing = command(session, 0, "#abcdef"); session.beginEdit("draft");
  expect(getWorkbookChartCategoryReadModel(session.snapshot(), objectId)?.enabled).toBe(false);
  expect(await session.execute(editing)).toMatchObject({status: "rejected", code: "editing"}); session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false}}});
  const before = session.snapshot().workbook;
  expect(getWorkbookChartCategoryReadModel(session.snapshot(), objectId)?.items).toHaveLength(3);
  expect(getWorkbookChartCategoryReadModel(session.snapshot(), objectId)?.items.every(item => item.resetColorCommand === null)).toBe(true);
  expect((await session.execute(command(session, 0, "#abcdef"))).status).toBe("rejected"); expect(session.snapshot().workbook).toBe(before);
  session.dispose();
  const ordinary = await fixture();
  await ordinary.execute({kind: "session.setChartType", sheetId, objectId, expectedRevision: ordinary.snapshot().workbook.revision, chartType: "line"});
  expect(getWorkbookChartCategoryReadModel(ordinary.snapshot(), objectId)).toMatchObject({enabled: false, items: [], readError: null});
  expect((await ordinary.execute(command(ordinary, 0, "#abcdef"))).status).toBe("rejected");
  await ordinary.execute({kind: "session.setChartSource", sheetId, objectId, expectedRevision: ordinary.snapshot().workbook.revision, source: null});
  await ordinary.execute({kind: "session.setChartType", sheetId, objectId, expectedRevision: ordinary.snapshot().workbook.revision, chartType: "pie"});
  expect(getWorkbookChartCategoryReadModel(ordinary.snapshot(), objectId)).toMatchObject({enabled: false, items: [], readError: null});
  ordinary.dispose();
});
it("reports bounded category-read failures and keeps chart deletion available", async () => {
  const session = createWorkbookSession({rows: 1000, cols: 10, calculationLimits: {maxCellReads: 50}}, () => {});
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Large", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: "pie",
      source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 999, col: 1}}}}}});
  const model = getWorkbookChartCategoryReadModel(session.snapshot(), objectId)!;
  expect(model.enabled).toBe(false); expect(model.items).toEqual([]); expect(model.readError).toBeTruthy();
  expect((await session.execute({kind: "chart.delete", objectIds: [objectId]})).status).toBe("committed");
  expect(getWorkbookChartCategoryReadModel(session.snapshot(), objectId)).toBeNull(); session.dispose();
});
