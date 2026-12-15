import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookPivotInsertion} from "../workbook-pivot-insertion";
import {getWorkbookActivePivotReport, getWorkbookPivotEditorReadModel} from "../workbook-pivot-editor";
async function fixture() {
  const session = createWorkbookSession({rows: 30, cols: 15}, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
  return session;
}
it("creates and selects an automatic report with exact workbook and selection undo/redo", async () => {
  const session = await fixture(), before = session.snapshot(), insertion = createWorkbookPivotInsertion(session), model = insertion.read();
  expect(model).toMatchObject({enabled: true, rowCount: 2, source: {kind: "range"}, fields: [{name: "Month"}, {name: "Sales"}]});
  if (!model.enabled) throw new Error("Expected source");
  expect((await insertion.submit({name: model.name, initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).status).toBe("committed");
  const after = session.snapshot();
  expect(after.activeSheetId).toBe("sheet-2"); expect(getWorkbookActivePivotReport(after)?.id).toBe("pivot-1");
  expect(after.workbook.pivotEditor("pivot-1")!.report.definition).toMatchObject({rowFieldIds: ["field-1"], measures: [{sourceFieldId: "field-2", summarizeBy: "sum"}]});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().activeSheetId).toBe("sheet-1"); expect(session.snapshot().selection).toEqual(before.selection);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  expect(session.snapshot().activeSheetId).toBe("sheet-2"); session.dispose();
});
it("keeps an initially empty report selectable at its authored anchor", async () => {
  const session = await fixture(), insertion = createWorkbookPivotInsertion(session);
  expect((await insertion.submit({name: "Empty", initialFieldPlacement: "empty", destination: {kind: "existingSheet", sheetId: "sheet-1", anchor: "F8"}})).status).toBe("committed");
  expect(session.snapshot().selection.activeCell).toEqual({row: 7, col: 5});
  expect(getWorkbookActivePivotReport(session.snapshot())?.id).toBe("pivot-1");
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.measures).toEqual([]);
  session.dispose();
});
it("captures the original source and rejects stale, disposed and invalid destination submissions", async () => {
  const session = await fixture(), insertion = createWorkbookPivotInsertion(session), before = session.snapshot().workbook;
  const history = session.snapshot().history;
  for (const [sheetId, anchor] of [["sheet-1", ""], ["sheet-1", "F8:G9"], ["missing", "F8"]]) {
    expect(await insertion.submit({name: "Bad", initialFieldPlacement: "automatic", destination: {kind: "existingSheet", sheetId: sheetId!, anchor: anchor!}}))
      .toMatchObject({status: "rejected", code: "invalidPivotDestination"});
    expect(session.snapshot().history).toEqual(history);
  }
  expect(session.snapshot().workbook).toBe(before);
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "99"}]});
  expect(await insertion.submit({name: "Stale", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: "Report"}})).toMatchObject({status: "rejected", code: "staleRevision"});
  insertion.dispose(); expect((await insertion.submit({name: "Closed", initialFieldPlacement: "empty", destination: {kind: "newSheet", name: "Closed"}})).status).toBe("rejected");
  expect(session.snapshot().workbook.sheets).toHaveLength(1); session.dispose();
});
it("uses the active table source and does not steal navigation while creation is queued", async () => {
  const session = await fixture();
  await session.execute({kind: "table.create", sheetId: "sheet-1", name: "SalesData", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  const insertion = createWorkbookPivotInsertion(session);
  expect(insertion.read()).toMatchObject({enabled: true, source: {kind: "table", tableId: "table-1"}});
  const pending = insertion.submit({name: "Report", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: "Report"}});
  session.select("sheet-1", {activeCell: {row: 12, col: 0}, ranges: [{start: {row: 12, col: 0}, end: {row: 12, col: 0}}]});
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().activeSheetId).toBe("sheet-1"); expect(session.snapshot().selection.activeCell.row).toBe(12);
  session.dispose();
});
it("uses a typed or picked source (on any sheet) instead of the captured one, and keeps the captured source when the label is unchanged", async () => {
  const session = await fixture();
  await session.createSheet("Data 2");
  session.select("sheet-2", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
  await session.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30");
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
  const insertion = createWorkbookPivotInsertion(session), model = insertion.read();
  if (!model.enabled) throw new Error("Expected source");
  expect(model.sourceLabel).toBe("'Sheet1'!A1:B3");
  const history = session.snapshot().history, before = session.snapshot().workbook;
  // Empty, unresolvable, missing sheet, blank cells, and headers without data rows.
  for (const source of ["", "nope", "'Missing'!A1:B3", "D1:E5", "'Data 2'!A1:C1"])
    expect(await insertion.submit({name: "Bad", initialFieldPlacement: "automatic", source, destination: {kind: "newSheet", name: "Pivot 1"}}))
      .toMatchObject({status: "rejected", code: "invalidPivotSource"});
  expect(session.snapshot().workbook).toBe(before); expect(session.snapshot().history).toEqual(history);
  expect((await insertion.submit({name: "Picked", initialFieldPlacement: "automatic", source: "'Data 2'!A1:C3",
    destination: {kind: "existingSheet", sheetId: "sheet-1", anchor: "F8"}})).status).toBe("committed");
  const picked = session.snapshot().workbook.pivotEditor("pivot-1")!;
  expect(picked.source).toMatchObject({kind: "range", sheetId: "sheet-2", range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}});
  // Automatic placement reads the picked source's fields: Region in Rows, Units and Sales summed.
  expect(picked.report.definition.rowFieldIds).toHaveLength(1);
  expect(picked.report.definition.measures.map(measure => measure.caption)).toEqual(["Sum of Units", "Sum of Sales"]);
  insertion.dispose();
  // A table source is labelled by its name, which is not a range reference: the unchanged label keeps the table.
  expect((await session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 1}, name: "Sales"})).status).toBe("committed");
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
  const again = createWorkbookPivotInsertion(session), current = again.read();
  if (!current.enabled) throw new Error("Expected source");
  expect(current.sourceLabel).toBe("Sales");
  expect((await again.submit({name: "Captured", initialFieldPlacement: "empty", source: " Sales ",
    destination: {kind: "existingSheet", sheetId: "sheet-1", anchor: "J8"}})).status).toBe("committed");
  expect(session.snapshot().workbook.pivotEditor("pivot-2")!.source).toMatchObject({kind: "table"});
  again.dispose(); session.dispose();
});
it("drafts a report from a blank cell: no captured source, but a provided source is resolved and created", async () => {
  const session = await fixture();
  session.select("sheet-1", {activeCell: {row: 10, col: 10}, ranges: [{start: {row: 10, col: 10}, end: {row: 10, col: 10}}]});
  const insertion = createWorkbookPivotInsertion(session), model = insertion.read();
  expect(model).toMatchObject({enabled: false, code: "emptySource", draft: {sourceSheetId: "sheet-1", name: "PivotTable1", newSheetName: "Pivot 1"}});
  const history = session.snapshot().history;
  for (const source of [undefined, "", "K11"])
    expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", ...(source === undefined ? {} : {source}),
      destination: {kind: "newSheet", name: "Pivot 1"}})).toMatchObject({status: "rejected", code: "invalidPivotSource"});
  expect(session.snapshot().history).toEqual(history);
  expect((await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", source: "A1:B3",
    destination: {kind: "existingSheet", sheetId: "sheet-1", anchor: "F8"}})).status).toBe("committed");
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.source).toMatchObject({kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}});
  insertion.dispose();
  // While editing nothing can be drafted.
  session.beginEdit();
  expect(createWorkbookPivotInsertion(session).read()).toEqual({enabled: false, code: "invalidSelection", draft: null});
  session.dispose();
});

it("uses PivotTable1-style defaults while reserving names across the whole workbook", async () => {
  const session = await fixture();
  const insertion = createWorkbookPivotInsertion(session);
  try {
    const first = insertion.read();
    expect(first).toMatchObject({enabled: true, name: "PivotTable1"});
    expect((await session.execute({kind: "sheet.create", name: "Report"})).status).toBe("committed");
    expect((await session.execute({kind: "pivot.create", name: "PivotTable1", sheetId: "sheet-2", anchor: {row: 0, col: 0},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"]},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
    expect(createWorkbookPivotInsertion(session).read()).toMatchObject({enabled: true, name: "PivotTable2"});
    expect(getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")?.duplicateName).toBe("PivotTable2");
    const report = getWorkbookActivePivotReport(session.snapshot());
    expect(report).toBeNull();
  } finally {session.dispose();}
});
