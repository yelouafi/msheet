import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
const viewport = {width: 650, height: 350, scrollLeft: 0, scrollTop: 0};
async function fixture() {
  const session = createWorkbookSession({rows: 100, cols: 30}, error => {throw error;});
  await session.pasteText("Region\tCity\tSales\nEast\tBoston\t20\nEast\tCambridge\t10\nWest\tMiami\t30");
  await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: ["region", "city", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region", "city"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  return session;
}
it("places member controls in the same captured frame and commits their descriptors", async () => {
  const session = await fixture(), snapshot = session.snapshot(), before = createWorkbookGridFrame(snapshot, viewport);
  expect(before.pivotMembers.map(model => model.readModel.label)).toEqual(["East", "West"]);
  for (const model of before.pivotMembers) {
    expect(model.buttonRect).toMatchObject({width: 16, height: 16});
    expect(model.buttonRect.left + 16).toBeLessThanOrEqual(model.paneRect.width);
    expect(model.buttonRect.top + 16).toBeLessThanOrEqual(model.paneRect.height);
  }
  expect((await session.execute(before.pivotMembers[0].readModel.command)).status).toBe("committed");
  expect(createWorkbookGridFrame(session.snapshot(), viewport).pivotMembers[0].readModel.expanded).toBe(false);
  expect(before.pivotMembers[0].readModel.expanded).toBe(true); session.dispose();
});
it("pins frozen member controls, clips scrollbars, and suppresses hidden rows", async () => {
  const session = await fixture(); await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 2, cols: 5});
  await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 150});
  const snapshot = session.snapshot(), initial = createWorkbookGridFrame(snapshot, {...viewport, width: 1000});
  const scrolled = createWorkbookGridFrame(snapshot, {...viewport, width: 1000, scrollLeft: 60, scrollTop: 70});
  const east = (frame: typeof initial) => frame.pivotMembers.find(item => item.readModel.label === "East")!;
  expect(east(initial)).toBeDefined(); expect(east(scrolled).buttonRect).toEqual(east(initial).buttonRect); expect(east(scrolled).paneRect).toEqual(east(initial).paneRect);
  expect(new Set(scrolled.pivotMembers.map(item => item.id)).size).toBe(scrolled.pivotMembers.length);
  await session.execute({kind: "sheet.setAxisVisibility", sheetId: "sheet-1", axis: "row", writes: [{index: 1, hidden: true}]});
  expect(createWorkbookGridFrame(session.snapshot(), viewport).pivotMembers.some(item => item.readModel.label === "East")).toBe(false);
  session.dispose();
});
