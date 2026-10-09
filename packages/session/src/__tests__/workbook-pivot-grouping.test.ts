import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookPivotEditorReadModel} from "../workbook-pivot-editor";
async function fixture() {
  const session = createWorkbookSession({rows: 50, cols: 15}, () => {});
  await session.pasteText("Date\tSales\n2024-01-01\t10\n2024-02-01\t20\n2025-01-01\t30");
  expect((await session.execute({kind: "pivot.create", name: "Dates", sheetId: "sheet-1", anchor: {row: 8, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, fieldIds: ["date", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["date"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const read = () => getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
  const grouping = () => read().areas.find(area => area.area === "rows")!.items[0]!.dateGrouping!;
  const command = (key: string) => grouping().options.find(option => option.key === key)!.command!;
  return {session, read, grouping, command};
}
it("groups dates, changes levels, removes grouping and restores exact history", async () => {
  const {session, read, grouping, command} = await fixture(), before = session.snapshot().workbook.document(), stale = command("months");
  expect(grouping().selectedKey).toBe("none");
  expect((await session.execute(command("yearsMonths"))).status).toBe("committed");
  expect(read().axisFields.map(field => field.id)).toEqual(["date:date-group:year", "date:date-group:month"]);
  const {getWorkbookPivotManualGroupingReadModel} = await import("../workbook-pivot-manual-grouping");
  expect(getWorkbookPivotManualGroupingReadModel(session.snapshot(), "pivot-1", "date")).toBeNull();
  expect((await session.execute(stale))).toMatchObject({status: "rejected", code: "staleRevision"});
  expect((await session.execute(command("years"))).status).toBe("committed");
  expect(read().axisFields.map(field => field.id)).toEqual(["date:date-group:year"]);
  const values = Array.from({length: 6}, (_, index) => session.snapshot().workbook.cell("sheet-1", {row: 9 + index, col: 5})?.value);
  expect(values.filter(value => typeof value === "object" && value && "kind" in value && value.kind === "number")).toEqual([{kind: "number", value: 30}, {kind: "number", value: 30}, {kind: "number", value: 60}]);
  const document = session.snapshot().workbook.document(), loaded = loadWorkbookSession(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status === "loaded") {expect(loaded.session.snapshot().workbook.document()).toEqual(document); loaded.session.dispose();}
  expect((await session.execute(command("none"))).status).toBe("committed");
  expect(read().axisFields.map(field => field.id)).toEqual(["date"]);
  await session.undo(); await session.undo(); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("clears obsolete axis settings and rebinds relative calculations atomically", async () => {
  const {session, read, command} = await fixture(); await session.execute(command("yearsMonths"));
  const month = "date:date-group:month";
  expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...read().report.definition,
    sort: [{fieldId: month, by: {kind: "label"}, direction: "descending"}], subtotals: [{fieldId: "date:date-group:year", mode: "automatic"}],
    showItemsWithNoDataFieldIds: [month], measures: [{...read().report.definition.measures[0]!, valueCalculation: {kind: "runningTotal", baseFieldId: month}}],
    filters: [{id: "report", kind: "items", fieldId: "sales", mode: "exclude", items: [{kind: "number", value: 20}]},
      {id: "label", kind: "label", fieldId: month, operator: "notEquals", value: "Missing"}],
  }}]})).status).toBe("committed");
  const before = session.snapshot().workbook.document();
  expect((await session.execute(command("years"))).status).toBe("committed");
  expect(read().report.definition).toMatchObject({sort: [], subtotals: [], showItemsWithNoDataFieldIds: [],
    measures: [{valueCalculation: {kind: "runningTotal", baseFieldId: "date"}}]});
  expect(read().report.definition.filters.map(filter => filter.id)).toEqual(["report"]);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("rejects malformed, non-date, non-axis and protected grouping without mutation", async () => {
  const {session, grouping, command} = await fixture(), before = session.snapshot().workbook;
  for (const edit of [{kind: "date", levels: ["month", "year"]}, {kind: "date", levels: ["year", "year"]}, {kind: "date", levels: null}, {kind: "unknown", levels: []}]) {
    expect((await session.execute({...command("years"), edit} as Parameters<typeof session.execute>[0])).status).toBe("rejected"); expect(session.snapshot().workbook).toBe(before);
  }
  for (const fieldId of ["sales", "missing", "date:date-group:year"]) {
    expect((await session.execute({...command("years"), fieldId})).status).toBe("rejected"); expect(session.snapshot().workbook).toBe(before);
  }
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  const previous = command("years");
  await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, pivotTables: false}}});
  expect(grouping().options).toHaveLength(11);
  expect(grouping().options.every(option => !option.command)).toBe(true);
  expect((await session.execute({...previous, expectedRevision: session.snapshot().workbook.revision})).status).toBe("rejected"); session.dispose();
});
it("drops explicit grouped base items when their grouping is replaced", async () => {
  const {session, read, command} = await fixture(); await session.execute(command("years"));
  expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...read().report.definition,
    measures: [{...read().report.definition.measures[0]!, valueCalculation: {kind: "differenceFrom", baseFieldId: "date:date-group:year", baseItem: {kind: "item", value: {kind: "number", value: 2024}}}}],
  }}]})).status).toBe("committed");
  const before = session.snapshot().workbook.document();
  expect((await session.execute(command("months"))).status).toBe("committed");
  expect(read().report.definition.measures[0]!.valueCalculation).toBeUndefined();
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
