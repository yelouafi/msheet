import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must not load legacy workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession} from "../runtime";
const id = "sheet-1";
async function fixture() {
  const session = createWorkbookSession({rows: 30, cols: 12}, error => {throw error;});
  await session.pasteText("Region\tSales\nEast\t10\nNorth\t20\nSouth\t30\nWest\t40");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId: id, anchor: {row: 8, col: 4},
    source: {kind: "range", sheetId: id, range: {start: {row: 0, col: 0}, end: {row: 4, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  await session.selectCell(id, {row: 9, col: 4}); return session;
}
async function menu(session: Awaited<ReturnType<typeof fixture>>, sectionId: string) {
  const result = await session.prepareContextMenu(id, {kind: "selection"});
  if (result.status !== "ready") throw Error("Expected menu");
  return result.readModel.sections.find(section => section.id === sectionId)!.items;
}
it("selects Pivot values, labels and report through menu descriptors without history mutations", async () => {
  const session = await fixture();
  try {
    const before = session.snapshot(), items = await menu(session, "pivotSelection");
    expect(items.map(item => item.id)).toEqual(["pivot.select.report", "pivot.select.labels", "pivot.select.values"]);
    for (const target of ["values", "labels", "report"] as const) {
      const item = items.find(item => item.id === `pivot.select.${target}`)!;
      expect(item.enabled).toBe(true); expect((await session.execute(item.command!)).status).toBe("unchanged");
      expect(session.snapshot().selection.ranges).toEqual(before.workbook.pivotSelectionRanges("pivot-1", target));
      expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
    }
  } finally {session.dispose();}
});
it("groups and ungroups selected Pivot labels through menu commands with exact history", async () => {
  const session = await fixture();
  try {
    session.goTo("E10:E11");
    const group = (await menu(session, "pivotGrouping")).find(item => item.id === "pivot.group")!;
    expect(group.enabled).toBe(true);
    expect(group.command).toMatchObject({kind: "session.editPivotManualGrouping", fieldId: "region", edit: {kind: "create", name: "Group1", memberIndices: [0, 1]}});
    const before = session.snapshot();
    expect((await session.execute(group.command!)).status).toBe("committed");
    const grouped = session.snapshot();
    expect(grouped.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect((await session.execute(group.command!)).status).toBe("rejected");
    session.goTo("E10");
    const ungroup = (await menu(session, "pivotGrouping")).find(item => item.id === "pivot.ungroup")!;
    expect(ungroup.enabled).toBe(true);
    expect(ungroup.command).toMatchObject({edit: {kind: "remove", groupIds: ["region:manual-group:1"]}});
    expect((await session.execute(ungroup.command!)).status).toBe("committed");
    const after = session.snapshot();
    expect(after.workbook.cell(id, {row: 9, col: 4})?.value).toBe("East");
    expect(after.workbook.cell(id, {row: 10, col: 4})?.value).toBe("North");
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(grouped.workbook.document());
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
});
