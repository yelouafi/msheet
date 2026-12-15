import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookPivotEditorReadModel} from "../workbook-pivot-editor";
import {getWorkbookPivotAxisPresentationReadModel, type WorkbookPivotAxisPresentationEdit} from "../workbook-pivot-axis-presentation";
async function fixture() {
  const session = createWorkbookSession({rows: 50, cols: 20}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Region\tMonth\tSales\nEast\tJan\t10\nEast\tFeb\t20\nWest\tJan\t60\nNorth\tJan\t5");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 8, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 4, col: 2}}, fieldIds: ["region", "month", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region", "month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const read = () => getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
  const field = (id = "region") => getWorkbookPivotAxisPresentationReadModel(session.snapshot(), "pivot-1", id)!;
  const edit = (edit: WorkbookPivotAxisPresentationEdit, fieldId = "region") => session.execute({kind: "session.editPivotAxisPresentation", pivotId: "pivot-1", sheetId,
    expectedRevision: session.snapshot().workbook.revision, fieldId, edit});
  const labels = () => Array.from({length: 12}, (_, index) => session.snapshot().workbook.cell(sheetId, {row: index + 9, col: 5})?.value)
    .filter(value => ["East", "West", "North"].includes(value as string)).filter((value, index, list) => index === 0 || list[index - 1] !== value);
  return {session, read, field, edit, labels};
}
it("sorts by labels and measures, resets source order and rejects stale descriptors", async () => {
  const {session, read, field, labels} = await fixture(), original = session.snapshot().workbook.document(), initial = field();
  expect(labels()).toEqual(["East", "West", "North"]);
  for (const [kind, expected] of [["labelAscending", ["East", "North", "West"]], ["labelDescending", ["West", "North", "East"]],
    ["valueAscending", ["North", "East", "West"]], ["valueDescending", ["West", "East", "North"]], ["source", ["East", "West", "North"]]] as const) {
    expect((await session.execute(field().sort.options.find(option => option.kind === kind)!.command!)).status).toBe("committed"); expect(labels()).toEqual(expected);
  }
  expect(await session.execute(initial.sort.options[1]!.command!)).toMatchObject({status: "rejected", code: "staleRevision"});
  expect(read().report.definition.sort).toEqual([]);
  for (let i = 0; i < 5; i++) await session.undo(); expect(session.snapshot().workbook.document()).toEqual(original);
  session.dispose();
});
it("adds and removes outer-field subtotals with exact undo", async () => {
  const {session, read, field} = await fixture(), original = session.snapshot().workbook.document(), height = read().retained!.range!.end.row;
  expect((await session.execute(field().subtotal.options[1]!.command!)).status).toBe("committed");
  expect(read().retained!.range!.end.row).toBeGreaterThan(height);
  expect(field().subtotal.mode).toBe("automatic");
  expect((await session.execute(field().subtotal.options[0]!.command!)).status).toBe("committed");
  expect(read().retained!.range!.end.row).toBe(height); expect(read().report.definition.subtotals).toEqual([]);
  await session.undo(); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(original);
  session.dispose();
});
it("maps authored grouped rules to their effective field and persists edits without duplicates", async () => {
  const {session, read, field} = await fixture(), definition = read().report.definition;
  expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition,
    manualGroupings: [{fieldId: "region", fieldName: "Area", groups: [{id: "group", name: "Combined", items: ["East", "West"]}]}],
    sort: [{fieldId: "region", by: {kind: "label"}, direction: "descending"}], subtotals: [{fieldId: "region", mode: "automatic"}],
  }}]})).status).toBe("committed");
  const id = "region:manual-group";
  expect(field(id)).toMatchObject({sort: {selectedKey: "label:descending"}, subtotal: {mode: "automatic"}});
  expect((await session.execute(field(id).sort.options.find(option => option.kind === "labelAscending")!.command!)).status).toBe("committed");
  expect((await session.execute(field(id).subtotal.options[0]!.command!)).status).toBe("committed");
  expect((await session.execute(field(id).subtotal.options[1]!.command!)).status).toBe("committed");
  expect(read().report.definition.sort).toEqual([{fieldId: id, by: {kind: "label"}, direction: "ascending"}]);
  expect(read().report.definition.subtotals).toEqual([{fieldId: id, mode: "automatic"}]);
  const document = session.snapshot().workbook.document(), loaded = loadWorkbookSession(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status === "loaded") {expect(loaded.session.snapshot().workbook.document()).toEqual(document); loaded.session.dispose();}
  session.dispose();
});
it("rejects unknown fields, invalid sort measures and protected changes", async () => {
  const {session, edit, field} = await fixture(), before = session.snapshot().workbook;
  for (const input of [{kind: "sort", rule: {direction: "ascending", by: {kind: "value", measureId: "missing"}}},
    {kind: "sort", rule: {direction: "wrong", by: {kind: "label"}}}, {kind: "subtotal", mode: "wrong"}, {kind: "showItemsWithNoData", show: "yes"}]) {
    expect((await edit(input as WorkbookPivotAxisPresentationEdit)).status).toBe("rejected"); expect(session.snapshot().workbook).toBe(before);
  }
  expect((await edit({kind: "subtotal", mode: "automatic"}, "sales")).status).toBe("rejected");
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, pivotTables: false}}});
  expect(field().sort.options).toHaveLength(5);
  expect(field().sort.options.every(option => !option.command)).toBe(true);
  expect((await edit({kind: "subtotal", mode: "automatic"})).status).toBe("rejected"); session.dispose();
});
it("restores filtered inner-axis members and undoes their visibility exactly", async () => {
  const {session, read, field} = await fixture();
  expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...read().report.definition,
    filters: [{id: "sales-filter", kind: "items", fieldId: "sales", mode: "exclude", items: [{kind: "number", value: 20}]}]}}]})).status).toBe("committed");
  const before = session.snapshot().workbook.document(), lastRow = read().retained!.range!.end.row;
  expect(field("month").showItemsWithNoData.checked).toBe(false);
  expect((await session.execute(field("month").showItemsWithNoData.command!)).status).toBe("committed");
  expect(field("month").showItemsWithNoData.checked).toBe(true);
  expect(read().retained!.range!.end.row).toBeGreaterThan(lastRow);
  expect((await session.execute(field("month").showItemsWithNoData.command!)).status).toBe("committed");
  expect(read().retained!.range!.end.row).toBe(lastRow);
  await session.undo(); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  session.dispose();
});
it("preserves sibling date levels when disabling one inherited no-data setting", async () => {
  const session = createWorkbookSession({rows: 40, cols: 15}, () => {});
  await session.pasteText("Date\tSales\n2024-01-01\t10\n2025-02-01\t20");
  expect((await session.execute({kind: "pivot.create", name: "Dates", sheetId: "sheet-1", anchor: {row: 6, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["date", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["date"], columnFieldIds: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}], filters: [],
      dateGroupings: [{fieldId: "date", levels: ["year", "month"]}], showItemsWithNoDataFieldIds: ["date"]}})).status).toBe("committed");
  const {getPivotDateGroupingFieldId} = await import("@msheet/pivot");
  const year = getPivotDateGroupingFieldId("date", "year"), month = getPivotDateGroupingFieldId("date", "month");
  const read = (id: string) => getWorkbookPivotAxisPresentationReadModel(session.snapshot(), "pivot-1", id)!;
  expect(read(year).showItemsWithNoData.checked).toBe(true); expect(read(month).showItemsWithNoData.checked).toBe(true);
  expect((await session.execute(read(month).showItemsWithNoData.command!)).status).toBe("committed");
  expect(read(year).showItemsWithNoData.checked).toBe(true); expect(read(month).showItemsWithNoData.checked).toBe(false);
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.showItemsWithNoDataFieldIds).toEqual([year]);
  const document = session.snapshot().workbook.document(), loaded = loadWorkbookSession(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status === "loaded") {expect(loaded.session.snapshot().workbook.document()).toEqual(document); loaded.session.dispose();}
  session.dispose();
});
