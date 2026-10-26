import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPivotEditorReadModel, prepareWorkbookPivotEditor} from "../workbook-pivot-editor";

async function fixture(definition: {rowFieldIds: string[]; columnFieldIds: string[]; measures: {id: string; sourceFieldId: string; caption: string; summarizeBy: "sum" | "count"}[]}) {
  const session = createWorkbookSession({rows: 40, cols: 25}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Month\tRegion\tSales\tUnits\nJan\tEast\t10\t1\nJan\tWest\t20\t2\nFeb\tEast\t30\t3");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 8, col: 6},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 3}}, fieldIds: ["month", "region", "sales", "units"], refreshPolicy: "manual"},
    definition: {...definition, filters: []}})).status).toBe("committed");
  const read = () => getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
  const field = (id: string) => read().fields.find(field => field.id === id)!;
  const definition$ = () => read().report.definition;
  return {session, read, field, definition: definition$};
}

it("checks a field into Values as Sum (numbers) or Rows (text) as one setDefinitions command and one undo entry", async () => {
  const {session, field, definition} = await fixture({rowFieldIds: ["month"], columnFieldIds: [], measures: []});
  expect(["month", "region", "sales", "units"].map(id => field(id).checked)).toEqual([true, false, false, false]);
  const check = field("sales").checkCommand!;
  expect(check).toMatchObject({kind: "session.editPivotField", edit: {kind: "check", fieldId: "sales"}});
  const prepared = prepareWorkbookPivotEditor(session.snapshot(), check);
  expect(prepared.status === "prepared" && prepared.command.kind === "pivot.setDefinitions" ? prepared.command.updates.length : null).toBe(1);
  const before = session.snapshot(), document = before.workbook.document();
  expect((await session.execute(check)).status).toBe("committed");
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  expect(definition().measures).toEqual([{id: "pivot-source-1:measure:1", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]);
  expect(field("sales").checked).toBe(true);
  expect((await session.execute(field("region").checkCommand!)).status).toBe("committed");
  expect(definition()).toMatchObject({rowFieldIds: ["month", "region"], columnFieldIds: []});
  // The field list tags each checked field with its areas.
  expect(["month", "region", "sales", "units"].map(id => field(id).placedIn)).toEqual([["rows"], ["rows"], ["values"], []]);
  expect(definition().measures).toHaveLength(1);
  await session.undo(); await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(document);
  session.dispose();
});

it("unchecks a field from every area with its filter criteria, and undo restores it exactly", async () => {
  const {session, field, definition} = await fixture({rowFieldIds: ["month"], columnFieldIds: ["region"],
    measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}, {id: "regions", sourceFieldId: "region", caption: "Regions", summarizeBy: "count"}]});
  const base = definition();
  expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...base, filters: [
    {id: "region-items", kind: "items", fieldId: "region", mode: "exclude", items: ["West"]},
    {id: "region-axis", kind: "axisItems", fieldId: "region", mode: "exclude", items: ["East"]},
    {id: "month-axis", kind: "axisItems", fieldId: "month", mode: "exclude", items: ["Feb"]}]}}]})).status).toBe("committed");
  const before = session.snapshot(), document = before.workbook.document();
  const uncheck = field("region").checkCommand!;
  expect(uncheck).toMatchObject({kind: "session.editPivotField", edit: {kind: "uncheck", fieldId: "region"}});
  const prepared = prepareWorkbookPivotEditor(before, uncheck);
  expect(prepared.status === "prepared" && prepared.command.kind === "pivot.setDefinitions" ? prepared.command.updates.length : null).toBe(1);
  expect((await session.execute(uncheck)).status).toBe("committed");
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  expect(definition()).toMatchObject({rowFieldIds: ["month"], columnFieldIds: [],
    measures: [{id: "sales", sourceFieldId: "sales"}], filters: [{id: "month-axis", fieldId: "month"}]});
  expect(definition().measures).toHaveLength(1);
  expect(definition().filters).toHaveLength(1);
  expect(field("region").checked).toBe(false);
  await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(document);
  expect(field("region").checked).toBe(true);
  session.dispose();
});

it("rejects a stale check or uncheck without publishing", async () => {
  const {session, field} = await fixture({rowFieldIds: ["month"], columnFieldIds: [], measures: []});
  const check = field("sales").checkCommand!, uncheck = field("month").checkCommand!;
  expect(check).toMatchObject({kind: "session.editPivotField", edit: {kind: "check", fieldId: "sales"}});
  expect(uncheck).toMatchObject({kind: "session.editPivotField", edit: {kind: "uncheck", fieldId: "month"}});
  // An unrelated edit publishes a new revision; both captured commands are now stale.
  expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 30, col: 10, input: "x"}]})).status).toBe("committed");
  const after = session.snapshot();
  for (const command of [check, uncheck]) {
    expect(await session.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
    expect(session.snapshot().workbook).toBe(after.workbook);
    expect(session.snapshot().history).toEqual(after.history);
  }
  // Placement that no longer matches is rejected at the current revision too.
  const current = (edit: {kind: "check" | "uncheck"; fieldId: string}) => ({kind: "session.editPivotField" as const, pivotId: "pivot-1", sheetId: "sheet-1",
    expectedRevision: session.snapshot().workbook.revision, edit});
  for (const edit of [{kind: "check" as const, fieldId: "month"}, {kind: "uncheck" as const, fieldId: "region"}, {kind: "check" as const, fieldId: "missing"}]) {
    expect((await session.execute(current(edit))).status).toBe("rejected");
    expect(session.snapshot().workbook).toBe(after.workbook);
  }
  // A field placed only in Filters is checked too, and unchecking removes it from there.
  expect((await session.execute(field("region").addCommands.find(option => option.area === "filters")!.command!)).status).toBe("committed");
  expect(field("region").checked).toBe(true);
  expect(field("region").placedIn).toEqual(["filters"]);
  expect((await session.execute(field("region").checkCommand!)).status).toBe("committed");
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.filters).toEqual([]);
  session.dispose();
});

it("gives a field checked after removing the first of two generated measures a new unique measure id", async () => {
  const {session, field, definition, read} = await fixture({rowFieldIds: ["month"], columnFieldIds: [], measures: []});
  // Both measures come from field commands, so they share the generated id scheme.
  expect((await session.execute(field("sales").checkCommand!)).status).toBe("committed");
  expect((await session.execute(field("units").checkCommand!)).status).toBe("committed");
  const [first, second] = definition().measures;
  expect(definition().measures).toHaveLength(2);
  const remove = read().areas.find(area => area.area === "values")!.items.find(item => item.id === first!.id)!.removeCommand!;
  expect((await session.execute(remove)).status).toBe("committed");
  const before = session.snapshot().workbook.document();
  expect((await session.execute(field("sales").checkCommand!)).status).toBe("committed");
  const measures = definition().measures;
  expect(measures).toHaveLength(2);
  expect(measures[0]).toEqual(second);
  expect(measures[1]).toMatchObject({sourceFieldId: "sales", summarizeBy: "sum"});
  expect(new Set(measures.map(measure => measure.id)).size).toBe(2);
  await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(before);
  session.dispose();
});
