import {expect, it} from "vitest";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookNamedRangeManagerReadModel, getWorkbookNamedRangeSelectionReference} from "../workbook-named-range-manager";

// The named-range panel keeps a Draft + Save draft captured on one revision (docs/named-range-manager.md): Save sends
// that revision, a save across any newer commit is rejected, and the read model shows the re-resolved definition.
const scope = {kind: "workbook" as const}, sheetId = "sheet-1", key = getNamedRangeStorageKey;
const model = (session: ReturnType<typeof createWorkbookSession>) => getWorkbookNamedRangeManagerReadModel(session.snapshot());

async function withAmount() {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.pasteText("4\t=Amount*2");
  expect(await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Amount", scope, reference: "A1"})).toMatchObject({ok: true});
  return session;
}

it("rejects a save queued behind a command that was not awaited, at execution", async () => {
  const session = await withAmount();
  const draftRevision = model(session).revision;
  const queued = session.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "9"}]});
  // The published revision still equals the draft's when Save runs; the queued write commits first.
  expect(session.snapshot().workbook.revision).toBe(draftRevision);
  const saved = session.dispatchNamedRangeCommand({kind: "updateNamedRange", id: key("Amount"), name: "Amount", scope,
    reference: "='Sheet1'!$A$1", comment: "Draft"}, draftRevision);
  expect((await queued).status).toBe("committed");
  expect(await saved).toEqual({ok: false, code: "staleRevision"});
  expect(session.snapshot().workbook.namedRanges[key("Amount")].comment).toBeUndefined();
  expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 0})?.input).toBe("9");
  session.dispose();
});

it("re-resolves the definition after a row insert while a draft is dirty, then saves on the new revision", async () => {
  const session = await withAmount();
  const draftRevision = model(session).revision;
  expect(model(session).items.map(item => item.reference)).toEqual(["='Sheet1'!$A$1"]);
  expect((await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1})).status).toBe("committed");
  const moved = model(session);
  expect(moved.items.map(item => item.reference)).toEqual(["='Sheet1'!$A$2"]);
  const save = (reference: string, revision: number) => session.dispatchNamedRangeCommand({kind: "updateNamedRange", id: key("Amount"),
    name: "Amount", scope, reference, comment: "Draft"}, revision);
  expect(await save("='Sheet1'!$A$1", draftRevision)).toEqual({ok: false, code: "staleRevision"});
  expect(session.snapshot().workbook.namedRanges[key("Amount")]).toMatchObject({start: {row: 1, col: 0}, end: {row: 1, col: 0}});
  expect(await save(moved.items[0].reference, moved.revision)).toMatchObject({ok: true, id: key("Amount")});
  expect(session.snapshot().workbook.namedRanges[key("Amount")]).toMatchObject({comment: "Draft", start: {row: 1, col: 0}, end: {row: 1, col: 0}});
  expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})).toMatchObject({input: "=Amount*2", value: {kind: "number", value: 8}});
  session.dispose();
});

it("rejects a save across an undo while dirty and leaves the undone state", async () => {
  const session = await withAmount();
  expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "5"}]})).status).toBe("committed");
  const draftRevision = model(session).revision;
  await session.undo();
  expect(model(session).revision).not.toBe(draftRevision);
  const before = session.snapshot().workbook.document();
  expect(await session.dispatchNamedRangeCommand({kind: "updateNamedRange", id: key("Amount"), name: "Total", scope,
    reference: "='Sheet1'!$A$1"}, draftRevision)).toEqual({ok: false, code: "staleRevision"});
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("4");
  session.dispose();
});

it("re-resolves names after their sheet is deleted while a draft is dirty: stale first, then #REF! or not found", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  expect((await session.execute({kind: "sheet.create", name: "Data"})).status).toBe("committed");
  const local = {kind: "worksheet" as const, sheetId: "sheet-2"};
  expect(await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Block", scope, reference: "='Data'!$B$2"})).toMatchObject({ok: true});
  expect(await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Local", scope: local, reference: "='Sheet1'!$A$1"})).toMatchObject({ok: true});
  const draftRevision = model(session).revision;
  expect(model(session).items.map(item => [item.name, item.reference])).toEqual([["Block", "='Data'!$B$2"], ["Local", "='Sheet1'!$A$1"]]);
  expect((await session.execute({kind: "sheet.delete", sheetId: "sheet-2"})).status).toBe("committed");
  // A workbook name that targeted the sheet stays as #REF!; a name scoped to it goes with it.
  expect(model(session).items.map(item => [item.name, item.reference])).toEqual([["Block", "=#REF!"]]);
  const block = {kind: "updateNamedRange" as const, id: key("Block"), name: "Block", scope, reference: "='Data'!$B$2", comment: "Draft"};
  const localDraft = {kind: "updateNamedRange" as const, id: key("Local", local), name: "Local", scope: local, reference: "='Sheet1'!$A$1", comment: "Draft"};
  expect(await session.dispatchNamedRangeCommand(block, draftRevision)).toEqual({ok: false, code: "staleRevision"});
  expect(await session.dispatchNamedRangeCommand(localDraft, draftRevision)).toEqual({ok: false, code: "staleRevision"});
  expect(await session.dispatchNamedRangeCommand(localDraft, model(session).revision)).toEqual({ok: false, code: "unknownSheet"});
  expect(await session.dispatchNamedRangeCommand({...block, reference: "=#REF!"}, model(session).revision)).toMatchObject({ok: true});
  expect(session.snapshot().workbook.namedRanges[key("Block")]).toMatchObject({comment: "Draft", referenceError: "#REF!"});
  expect(Object.keys(session.snapshot().workbook.namedRanges)).toEqual([key("Block")]);
  session.dispose();
});

it("renames a name that formulas use in one history step, and undo restores both", async () => {
  const session = await withAmount();
  await session.clearHistory();
  const before = session.snapshot().workbook.document();
  expect(await session.dispatchNamedRangeCommand({kind: "updateNamedRange", id: key("Amount"), name: "Price", scope,
    reference: model(session).items[0].reference}, model(session).revision)).toMatchObject({ok: true, id: key("Price")});
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})).toMatchObject({input: "=Price*2", value: {kind: "number", value: 8}});
  expect(model(session).items.map(item => item.name)).toEqual(["Price"]);
  expect(session.snapshot().history.undoDepth).toBe(1);
  await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.input).toBe("=Amount*2");
  session.dispose();
});

it("filters and sorts the list in the read model", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const cell = {row: 0, col: 0};
  for (const command of [
    {kind: "cells.write" as const, sheetId, writes: [{row: 0, col: 0, input: "Region"}, {row: 1, col: 0, input: "East"}, {row: 4, col: 4, input: "30"}]},
    {kind: "table.create" as const, sheetId, start: cell, end: {row: 1, col: 0}, name: "Sales"},
    {kind: "name.setFormula" as const, sheetId, baseCell: cell, name: "Rate", refersTo: "=0.2", comment: "b"},
    {kind: "name.setFormula" as const, sheetId, baseCell: cell, name: "Broken", refersTo: "=1/0"},
    {kind: "name.setRange" as const, sheetId, name: "Item10", start: {row: 4, col: 4}, end: {row: 4, col: 4}, comment: "a"},
    {kind: "name.setRange" as const, sheetId, name: "Item9", start: {row: 2, col: 1}, end: {row: 2, col: 1}, scope: {kind: "worksheet" as const, sheetId}},
  ]) expect((await session.execute(command)).status).toBe("committed");
  const names = (view: Parameters<typeof getWorkbookNamedRangeManagerReadModel>[1]) =>
    getWorkbookNamedRangeManagerReadModel(session.snapshot(), view).visibleItems.map(item => item.name);
  expect(names(undefined)).toEqual(["Broken", "Item9", "Item10", "Rate", "Sales"]);
  expect(names({descending: true})).toEqual(["Sales", "Rate", "Item10", "Item9", "Broken"]);
  expect(names({filter: "errors"})).toEqual(["Broken"]);
  expect(names({filter: "noErrors"})).toEqual(["Item9", "Item10", "Rate", "Sales"]);
  expect(names({filter: "worksheet"})).toEqual(["Item9"]);
  expect(names({filter: "workbook"})).toEqual(["Broken", "Item10", "Rate", "Sales"]);
  expect(names({filter: "defined"})).toEqual(["Broken", "Item9", "Item10", "Rate"]);
  expect(names({filter: "tables"})).toEqual(["Sales"]);
  // Workbook scope ("") sorts before a sheet name; ties keep the name order.
  expect(names({sort: "scope"})).toEqual(["Broken", "Item10", "Rate", "Sales", "Item9"]);
  expect(names({sort: "scope", descending: true})).toEqual(["Item9", "Broken", "Item10", "Rate", "Sales"]);
  // Locale collation: the quoted sheet references sort before formula text.
  expect(names({sort: "reference", filter: "defined"})).toEqual(["Item9", "Item10", "Rate", "Broken"]);
  expect(names({sort: "value", filter: "noErrors"})).toEqual(["Item9", "Sales", "Rate", "Item10"]);
  expect(names({sort: "comment", filter: "defined", descending: true})).toEqual(["Rate", "Item10", "Broken", "Item9"]);
  // The full list keeps its canonical (non-numeric) name order whatever the view; the name sort is numeric-aware.
  expect(getWorkbookNamedRangeManagerReadModel(session.snapshot(), {filter: "tables"}).items.map(item => item.name))
    .toEqual(["Broken", "Item10", "Item9", "Rate", "Sales"]);
  session.dispose();
});

it("formats a captured selection as the new-name reference on its own sheet, or nothing when it is gone", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  expect((await session.execute({kind: "sheet.create", name: "Data"})).status).toBe("committed");
  const selection = {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 2, col: 2}, end: {row: 1, col: 1}}]};
  expect(getWorkbookNamedRangeSelectionReference(session.snapshot(), "sheet-2", selection)).toBe("='Data'!$B$2:$C$3");
  expect((await session.execute({kind: "sheet.rename", sheetId: "sheet-2", name: "It's"})).status).toBe("committed");
  expect(getWorkbookNamedRangeSelectionReference(session.snapshot(), "sheet-2", selection)).toBe("='It''s'!$B$2:$C$3");
  expect(getWorkbookNamedRangeSelectionReference(session.snapshot(), "sheet-2", {...selection, ranges: [...selection.ranges, selection.ranges[0]]})).toBe("");
  expect((await session.execute({kind: "sheet.delete", sheetId: "sheet-2"})).status).toBe("committed");
  expect(getWorkbookNamedRangeSelectionReference(session.snapshot(), "sheet-2", selection)).toBe("");
  session.dispose();
});

it("deletes a batch of names as one history entry with exact undo, and rejects a batch with a table name atomically", async () => {
  const session = await withAmount();
  for (const [name, reference] of [["Price", "B1"], ["Units", "C1"]]) {
    expect(await session.dispatchNamedRangeCommand({kind: "createNamedRange", name, scope, reference})).toMatchObject({ok: true});
  }
  expect((await session.execute({kind: "table.create", sheetId, start: {row: 4, col: 0}, end: {row: 5, col: 1}, name: "Sales"})).status).toBe("committed");
  await session.clearHistory();
  const before = session.snapshot().workbook.document();
  const table = model(session).items.find(item => item.kind === "tableName")!;
  expect(table.removable).toBe(false);
  expect(await session.dispatchNamedRangeCommand({kind: "deleteNamedRanges", ids: [key("Price"), table.id]}, model(session).revision))
    .toEqual({ok: false, code: "notFound"});
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect(await session.dispatchNamedRangeCommand({kind: "deleteNamedRanges", ids: [key("Amount"), key("Units")]}, model(session).revision)).toMatchObject({ok: true});
  expect(model(session).items.map(item => item.name)).toEqual(["Price", "Sales"]);
  expect(session.snapshot().history.undoDepth).toBe(1);
  const after = session.snapshot().workbook.document();
  await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect(model(session).items.map(item => item.name)).toEqual(["Amount", "Price", "Sales", "Units"]);
  await session.redo();
  expect(session.snapshot().workbook.document()).toEqual(after);
  session.dispose();
});

it("rejects a batch that includes a generated name without deleting the others", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.pasteText("Region\tSales\nEast\t20\nWest\t30");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 4},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const range = session.snapshot().workbook.pivotReports()[0].range!;
  session.select(sheetId, {activeCell: range.start, ranges: [range]});
  expect(await session.commitNameBoxValue("PivotReport")).toMatchObject({ok: true});
  expect(await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Amount", scope, reference: "B2"})).toMatchObject({ok: true});
  const generated = model(session).items.find(item => item.name === "PivotReport")!;
  expect(generated).toMatchObject({managedBy: "pivot", removable: false});
  const before = session.snapshot().workbook.document();
  expect(await session.dispatchNamedRangeCommand({kind: "deleteNamedRanges", ids: [key("Amount"), generated.id]}, model(session).revision))
    .toEqual({ok: false, code: "generatedRange"});
  expect(session.snapshot().workbook.document()).toEqual(before);
  session.dispose();
});
