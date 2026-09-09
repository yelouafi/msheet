import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookPivotEditorReadModel} from "../workbook-pivot-editor";
async function fixture() {
  const session = createWorkbookSession({rows: 40, cols: 15}, () => {});
  await session.pasteText("Age\tSales\n5\t10\n15\t20\n25\t30");
  expect((await session.execute({kind: "pivot.create", name: "Ages", sheetId: "sheet-1", anchor: {row: 8, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, fieldIds: ["age", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["age"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const read = () => getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
  const grouping = () => read().areas.find(area => area.area === "rows")!.items[0]!.numericGrouping!;
  const command = (start = "0", end = "30", step = "20") => ({...grouping().target!, edit: {kind: "numeric" as const, start, end, step}});
  return {session, read, grouping, command};
}
it("groups numeric intervals, changes boundaries, clears and restores exact history", async () => {
  const {session, read, grouping, command} = await fixture(), before = session.snapshot().workbook.document(), stale = command();
  expect((await session.execute(command())).status).toBe("committed");
  expect(grouping()).toMatchObject({start: "0", end: "30", step: "20"});
  expect(read().axisFields.map(field => field.id)).toEqual(["age:numeric-group"]);
  const {getWorkbookPivotManualGroupingReadModel} = await import("../workbook-pivot-manual-grouping");
  expect(getWorkbookPivotManualGroupingReadModel(session.snapshot(), "pivot-1", "age")).toBeNull();
  expect([9, 10, 11].map(row => session.snapshot().workbook.cell("sheet-1", {row, col: 5})?.value)).toEqual([
    {kind: "number", value: 30}, {kind: "number", value: 30}, {kind: "number", value: 60}]);
  expect(await session.execute(stale)).toMatchObject({status: "rejected", code: "staleRevision"});
  expect((await session.execute(command("0", "30", "10"))).status).toBe("committed");
  const document = session.snapshot().workbook.document(), loaded = loadWorkbookSession(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status === "loaded") {expect(loaded.session.snapshot().workbook.document()).toEqual(document); loaded.session.dispose();}
  expect((await session.execute(grouping().clearCommand!)).status).toBe("committed");
  expect(read().axisFields.map(field => field.id)).toEqual(["age"]);
  await session.undo(); await session.undo(); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("validates numeric bounds, intervals, field placement and protection", async () => {
  const {session, grouping, command} = await fixture(), before = session.snapshot().workbook;
  for (const values of [["", "30", "10"], ["30", "0", "10"], ["0", "0", "10"], ["0", "30", "0"], ["0", "30", "-1"], ["NaN", "30", "10"], ["0", "Infinity", "10"], ["0", "30", "9".repeat(257)]]) {
    expect((await session.execute(command(...values as [string, string, string]))).status).toBe("rejected"); expect(session.snapshot().workbook).toBe(before);
  }
  expect((await session.execute({...command(), fieldId: "sales"})).status).toBe("rejected");
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  const previous = command();
  await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, pivotTables: false}}});
  expect(grouping().target).toBeNull();
  expect((await session.execute({...previous, expectedRevision: session.snapshot().workbook.revision})).status).toBe("rejected"); session.dispose();
});
it("preserves settings for unchanged intervals and clears them when boundaries change", async () => {
  const {session, read, grouping, command} = await fixture(); await session.execute(command());
  expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...read().report.definition,
    sort: [{fieldId: "age:numeric-group", by: {kind: "label", }, direction: "descending"}],
    showItemsWithNoDataFieldIds: ["age:numeric-group"],
  }}]})).status).toBe("committed");
  const before = session.snapshot().workbook.document();
  await session.execute(command("0.0", "30.0", "20.0"));
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect((await session.execute(command("0", "30", "10"))).status).toBe("committed");
  expect(read().report.definition).toMatchObject({sort: [], showItemsWithNoDataFieldIds: []});
  expect(grouping().step).toBe("10"); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("parses and presents numeric grouping with workbook separators", async () => {
  const {session, read, grouping, command} = await fixture();
  expect((await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: " "}})).status).toBe("committed");
  expect((await session.execute(command("0,5", "30,5", "10,5"))).status).toBe("committed");
  expect(grouping()).toMatchObject({start: "0,5", end: "30,5", step: "10,5"});
  expect(read().report.definition.numericGroupings).toEqual([{fieldId: "age", start: {kind: "number", value: 0.5}, end: {kind: "number", value: 30.5}, step: {kind: "number", value: 10.5}}]); session.dispose();
});
