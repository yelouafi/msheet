import { expect, it } from "vitest";
import { createWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime } from "@msheet/workbook-runtime";

async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected commit");
  return result.commit;
}

it("exports logical authored cells separately from error and spill results", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), sheetId = "sheet-1";
  await commit(runtime, {kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "={1,2}"}, {row: 1, col: 0, input: "=1/0"}, {row: 2, col: 0, input: "text"},
  ]});
  const snapshot = runtime.snapshot(), document = snapshot.document();
  expect(document.sheets[sheetId].cells.map(({row, col}) => [row, col])).toEqual([[0, 0], [1, 0], [2, 0]]);
  expect(document.sheets[sheetId].cells[0].data.content).toEqual({kind: "formula", formula: "={1,2}"});
  expect(document.results.cells[sheetId].find(cell => cell.row === 0 && cell.col === 1)?.data)
    .toMatchObject({value: {kind: "number", value: 2}, spill: {kind: "child", anchor: {row: 0, col: 0}}});
  expect(document.results.cells[sheetId].find(cell => cell.row === 1)?.data.value).toMatchObject({kind: "error"});
  expect(Object.keys(document.results).sort()).toEqual(["cells", "evaluation", "filteredRows", "formulaEvaluations", "pivots"]);
  expect(document).not.toHaveProperty("identities");
  expect(document).not.toHaveProperty("calculation");
  expect(JSON.parse(JSON.stringify(document))).toEqual(document);
  expect(Object.isFrozen(document.sheets[sheetId].cells[0].data.content)).toBe(true);
  expect(() => { (document.sheetOrder as string[]).push("corrupted"); }).toThrow();
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "7"}]});
  expect(snapshot.document()).toEqual(document);
  expect(runtime.snapshot().document().sheets[sheetId].cells[0].data.content).toMatchObject({kind: "literal", input: "7"});
});

it("preserves a manual Pivot's captured source and layout alongside newer authored source cells", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await commit(runtime, {kind: "sheet.create", name: "Report"});
  await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"},
  ]});
  await commit(runtime, {kind: "pivot.create", name: "Sales", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["group", "amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}});
  const before = runtime.snapshot().document();
  const edit = await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "99"}]});
  const after = runtime.snapshot().document();
  expect(after.sheets["sheet-1"].cells.find(cell => cell.row === 1 && cell.col === 1)?.data.content).toMatchObject({input: "99"});
  expect(after.results.pivots["pivot-1"]).toEqual(before.results.pivots["pivot-1"]);
  expect(after.results.pivots["pivot-1"].sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 3});
  expect(after.results.pivots["pivot-1"].layout.cells.length).toBeGreaterThan(0);
  expect(after.sheets["sheet-2"].cells).toEqual([]);
  expect(JSON.parse(JSON.stringify(after))).toEqual(after);
  expect((await runtime.restore(edit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before);
});

it("exports sparse logical cells without traversing a huge blank worksheet grid", async () => {
  const runtime = createWorkbookRuntime({rows: 1_000_000_000, cols: 1_000_000_000, calculationLimits: {maxCellReads: 5, maxMaterializedCells: 10, maxArrayCells: 1}}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 999_999_999, col: 999_999_999, input: "7"}]});
  const document = runtime.snapshot().document();
  expect(document.sheets["sheet-1"].cells).toHaveLength(1);
  expect(document.sheets["sheet-1"].cells[0]).toMatchObject({row: 999_999_999, col: 999_999_999});
});

it("exports regardless of calculation limits and leaves retained reads and command processing usable", async () => {
  const runtime = createWorkbookRuntime({calculationLimits: {maxMaterializedCells: 4}}, () => {});
  const initial = runtime.snapshot();
  for (let row = 0; row < 3; row++) await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [{row, col: 0, input: "7"}]});
  const exported = runtime.snapshot().document();
  expect(exported.sheets["sheet-1"].cells.map(cell => [cell.row, cell.col])).toEqual([[0, 0], [1, 0], [2, 0]]);
  expect(initial.document().sheets["sheet-1"].cells).toEqual([]);
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
  await commit(runtime, {kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false});
  expect(runtime.snapshot().sheet("sheet-1").showGridlines).toBe(false);
});
