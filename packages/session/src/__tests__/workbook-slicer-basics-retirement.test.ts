import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, getWorkbookSlicerInsertionReadModel, getWorkbookSlicerReadModel, getWorkbookSlicerEditorReadModel, getWorkbookSelectedSlicerId, getWorkbookPivotEditorReadModel} from "../runtime";
const definition = {rowFieldIds: ["product"], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum" as const}]};
const source = {kind: "range" as const, sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: ["region", "product", "sales"], refreshPolicy: "manual" as const};
async function fixture() {
  const s = createWorkbookSession({rows: 30, cols: 12}, error => {throw error;});
  try {
    await s.pasteText("Region\tProduct\tSales\nEast\tApples\t10\nEast\tPears\t20\nWest\tApples\t5");
    expect(await s.execute({kind: "pivot.create", name: "PivotTable1", sheetId: "sheet-1", anchor: {row: 8, col: 0}, source, definition})).toMatchObject({status: "committed"});
    s.goTo("A9"); await s.clearHistory(); return s;
  } catch (error) {s.dispose(); throw error;}
}
async function insert(s: ReturnType<typeof createWorkbookSession>, fieldId: string) {
  const model = getWorkbookSlicerInsertionReadModel(s.snapshot(), "pivot-1");
  if (!model.enabled) throw Error("Expected slicer insertion");
  expect(await s.execute({kind: "session.insertSlicer", expectedRevision: model.expectedRevision,
    definition: {...model.fields.find(field => field.id === fieldId)!.definition,
      anchor: {cell: model.preferredCell, offsetX: 0, offsetY: 0, width: 220, height: 280}}})).toMatchObject({status: "committed"});
}
const read = (s: ReturnType<typeof createWorkbookSession>) => getWorkbookSlicerReadModel(s.snapshot(), "object-1")!;
const edit = (s: ReturnType<typeof createWorkbookSession>) => getWorkbookSlicerEditorReadModel(s.snapshot(), "object-1")!;

it("exposes the original insertion and member selection descriptors with exact history", async () => {
  const s = await fixture();
  try {
    const before = s.snapshot(), model = getWorkbookSlicerInsertionReadModel(before, "pivot-1");
    expect(model).toMatchObject({enabled: true, preferredCell: {row: 8, col: 2}, fields: [{id: "region", name: "Region"}, {id: "product", name: "Product"}, {id: "sales", name: "Sales"}]});
    expect(before.workbook.pivotEditor("pivot-1")!.retained!.sourceFields).toMatchObject([{kind: "text"}, {kind: "text"}, {kind: "number"}]);
    await insert(s, "region");
    const inserted = s.snapshot(), initial = read(s);
    expect(getWorkbookSelectedSlicerId(inserted)).toBe("object-1");
    expect(initial).toMatchObject({fieldName: "Region", selectionActive: false, members: [
      {key: "string:4:East", label: "East", count: 2, selected: true}, {key: "string:4:West", label: "West", count: 1, selected: true},
    ]});
    expect(edit(s).connections).toMatchObject([{id: "pivot-1", name: "PivotTable1", connected: true}]);
    expect(initial.members[0].toggleCommand).toMatchObject({kind: "session.selectSlicerMembers", objectId: "object-1", selection: {kind: "toggle", key: "string:4:East"}});
    expect(s.selectSheetObject(null)).toBe(true);
    expect(getWorkbookSelectedSlicerId(s.snapshot())).toBeNull(); expect(getWorkbookSlicerEditorReadModel(s.snapshot())).toBeNull();
    expect(read(s).fieldName).toBe("Region"); expect(s.selectSheetObject("object-1")).toBe(true);
    expect(await s.execute(initial.members[0].toggleCommand!)).toMatchObject({status: "committed"});
    const selected = s.snapshot();
    expect(read(s)).toMatchObject({selectionActive: true, members: [{selected: false}, {selected: true}]});
    expect(selected.workbook.pivotEditor("pivot-1")!.report.definition.filters).toMatchObject([{kind: "slicerItems", items: ["West"]}]);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(inserted.workbook.document()); expect(read(s).selectionActive).toBe(false);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(selected.workbook.document());
    await s.undo(); await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(selected.workbook.document());
    expect(initial.members.every(member => member.selected)).toBe(true);
  } finally {s.dispose();}
});
it("retains the original currency member label from the refreshed source format", async () => {
  const s = await fixture();
  try {
    await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 2, input: "1234.5"}]});
    await s.execute({kind: "cells.format", sheetId: "sheet-1", writes: [1, 2, 3].map(row => ({row, col: 2, format: {displayFormat: '"$"#,##0.00'}}))});
    expect(await s.execute(getWorkbookPivotEditorReadModel(s.snapshot())!.refreshCommand!)).toMatchObject({status: "committed"});
    const before = s.snapshot(); await insert(s, "sales"); const after = s.snapshot();
    expect(read(s).members).toEqual(expect.arrayContaining([expect.objectContaining({label: "$1,234.50"})]));
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(read(s).members).toEqual(expect.arrayContaining([expect.objectContaining({label: "$1,234.50"})]));
  } finally {s.dispose();}
});
it("connects compatible reports, excludes other sources and restores exact filter history", async () => {
  const s = await fixture();
  try {
    for (const [name, row, input] of [["PivotTable2", 16, {kind: "existing", sourceId: "pivot-source-1"}], ["PivotTable3", 22, source]] as const) {
      expect(await s.execute({kind: "pivot.create", name, sheetId: "sheet-1", anchor: {row, col: 0}, source: input, definition})).toMatchObject({status: "committed"});
    }
    await insert(s, "region"); const before = s.snapshot();
    expect(edit(s).connections.map(({id, name, connected}) => ({id, name, connected}))).toEqual([
      {id: "pivot-1", name: "PivotTable1", connected: true}, {id: "pivot-2", name: "PivotTable2", connected: false},
    ]);
    expect(edit(s).connections[0].command).toBeNull();
    expect(await s.execute({...edit(s).target!, edit: {kind: "connections", pivotIds: ["pivot-1", "pivot-3"]}})).toMatchObject({status: "rejected", code: "invalidSlicerConnections"});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    expect(await s.execute(edit(s).connections[1].command!)).toMatchObject({status: "committed"}); const connected = s.snapshot();
    expect(await s.execute(read(s).members.find(member => member.label === "West")!.selectCommand!)).toMatchObject({status: "committed"}); const filtered = s.snapshot();
    for (const id of ["pivot-1", "pivot-2"]) expect(filtered.workbook.pivotEditor(id)!.report.definition.filters).toMatchObject([{kind: "slicerItems", items: ["West"]}]);
    expect(filtered.workbook.pivotEditor("pivot-3")!.report.definition.filters).toEqual([]);
    expect(await s.execute(edit(s).connections.find(connection => connection.id === "pivot-1")!.command!)).toMatchObject({status: "committed"}); const disconnected = s.snapshot();
    expect(disconnected.workbook.pivotEditor("pivot-1")!.report.definition.filters).toEqual([]);
    expect(edit(s).connections.filter(connection => connection.connected).map(connection => connection.id)).toEqual(["pivot-2"]);
    for (const snapshot of [filtered, connected, before]) {await s.undo(); expect(s.snapshot().workbook.document()).toEqual(snapshot.workbook.document());}
    for (const snapshot of [connected, filtered, disconnected]) {await s.redo(); expect(s.snapshot().workbook.document()).toEqual(snapshot.workbook.document());}
  } finally {s.dispose();}
});
