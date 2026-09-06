import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import { decodeDocumentAuthored } from "../decode-document-authored";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

async function fixture() {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "table.create", name: "Sales", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 3, col: 1}});
  await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
  const columnId = runtime.snapshot().tables["table-1"].columns[0].id;
  await runtime.execute({kind: "table.setColumnTotal", tableId: "table-1", columnId, total: {kind: "aggregate", function: "sum"}});
  return {runtime, columnId};
}
function content(runtime: WorkbookRuntime, row: number) {
  const cell = readStoredCell<AuthoredCell>(runtime.read().state.document.sheets["sheet-1"].cells, row, 0);
  return cell.present ? cell.value.content : {kind: "literal", input: "", value: null};
}
function decode(runtime: WorkbookRuntime) {
  const {results: _results, ...authored} = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  return decodeDocumentAuthored(authored, createCalculationBudget(resolveCalculationLimits()));
}

it.each(["Custom label", "42", "=A2+10", ""])("preserves direct total override %j across resize and visibility with owned persistence", async input => {
  const {runtime} = await fixture();
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 4, col: 0, input}]})).status).toBe("committed");
  const original = content(runtime, 4);
  expect(runtime.snapshot().tables["table-1"].columns[0]).toMatchObject({total: {function: "sum"}, totalOverride: original});
  expect((await runtime.execute({kind: "table.resizeRows", tableId: "table-1", bodyRows: 6, newRowsPolicy: "preserve", totalsContentPolicy: "reject"})).status).toBe("committed");
  expect(content(runtime, 7)).toEqual(original);
  expect((await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: false})).status).toBe("committed");
  expect(decode(runtime).document.tables["table-1"].columns[0]).toHaveProperty("totalOverride", original);
  expect((await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true})).status).toBe("committed");
  expect(content(runtime, 7)).toEqual(original);
  expect(decode(runtime).document.tables["table-1"].columns[0]).toHaveProperty("totalOverride", original);
});

it("explicit total definitions clear overrides even when the configured aggregate is unchanged", async () => {
  const {runtime, columnId} = await fixture();
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 4, col: 0, input: "Mine"}]});
  const before = runtime.read().state; let publications = 0; runtime.subscribe(() => publications++);
  const reset = await runtime.execute({kind: "table.setColumnTotal", tableId: "table-1", columnId, total: {kind: "aggregate", function: "sum"}});
  expect(reset.status).toBe("committed"); expect(publications).toBe(1);
  expect(runtime.snapshot().tables["table-1"].columns[0]).not.toHaveProperty("totalOverride");
  expect(content(runtime, 4)).toMatchObject({kind: "formula"});
  if (reset.status !== "committed") throw new Error("Expected commit");
  const after = runtime.read().state;
  await runtime.restore(reset.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(reset.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("rewrites retained override formulas when a referenced worksheet is renamed", async () => {
  const {runtime} = await fixture();
  await runtime.execute({kind: "sheet.create", name: "Data"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 4, col: 0, input: "=Data!A1"}]});
  expect((await runtime.execute({kind: "sheet.rename", sheetId: "sheet-2", name: "Renamed"})).status).toBe("committed");
  expect(runtime.snapshot().tables["table-1"].columns[0].totalOverride).toEqual(content(runtime, 4));
  expect(content(runtime, 4)).toMatchObject({kind: "formula", formula: "=Renamed!A1"});
  expect(() => decode(runtime)).not.toThrow();
});

it("rejects forged visible totals and discards overrides from failed batches", async () => {
  const {runtime} = await fixture(), before = runtime.read();
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 4, col: 0, input: "Mine"}]},
    {kind: "cells.write", sheetId: "missing", writes: []},
  ]})).status).toBe("rejected");
  expect(runtime.read()).toBe(before);
  const {results: _results, ...authored} = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  authored.sheets["sheet-1"].cells.find((cell: any) => cell.row === 4 && cell.col === 0).data.content = {kind: "literal", input: "Mine", value: "Mine", source: {kind: "text"}};
  expect(() => decodeDocumentAuthored(authored, createCalculationBudget(resolveCalculationLimits()))).toThrow("Table total cells disagree");
});
