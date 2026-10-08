import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
const sheetId = "sheet-1", tableId = "table-1";
const options = {mode: "formula" as const, operation: "none" as const, skipBlanks: false, transpose: false};
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Item"}, {row: 0, col: 1, input: "Derived"}, {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "3"},
  ]});
  await runtime.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  return runtime;
}
it("infers a column from Paste Special formulas and restores exact history", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "=C1*3"}]});
    const source = runtime.snapshot().captureRange(sheetId, range(0, 3)), before = runtime.snapshot();
    const result = await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange: range(1, 1), options});
    expect(result.status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns[1].calculatedFormula).toBe("=A2*3");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})?.value).toEqual({kind: "number", value: 9});
    if (result.status !== "committed") throw Error("Expected commit");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
it("releases the calculated template when pasted values replace every formula", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 1, input: "=A2*2"});
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "=1+1"}]});
    const source = runtime.snapshot().captureRange(sheetId, range(0, 3));
    expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange: range(1, 1, 2, 1), options: {...options, mode: "values"}})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns[1].calculatedFormula).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})?.value).toEqual({kind: "number", value: 2});
  } finally {runtime.dispose();}
});
it("grows through successful adjacent values but stops at skipped blank rows", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "4"}, {row: 2, col: 3, input: "6"}]});
    const source = runtime.snapshot().captureRange(sheetId, range(0, 3, 2, 3));
    expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange: range(3, 0, 5, 0), options: {...options, mode: "values", skipBlanks: true}})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].range.end).toEqual({row: 3, col: 1});
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 0})?.value).toEqual({kind: "number", value: 6});
  } finally {runtime.dispose();}
});
it("leaves table content semantics unchanged for format-only paste", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "=A2*2"}, {row: 0, col: 2, input: "Outside"}]});
    await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 3, format: {bold: true}}]});
    const source = runtime.snapshot().captureRange(sheetId, range(0, 3)), before = runtime.snapshot().tables;
    for (const targetRange of [range(1, 1), range(0, 2)]) {
      expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange, options: {...options, mode: "formats"}})).status).toBe("committed");
    }
    expect(runtime.snapshot().tables).toEqual(before);
  } finally {runtime.dispose();}
});
it("treats arithmetic results as literal overrides and releases a fully replaced template", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 1, input: "=A2*2"});
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "2"}]});
    const source = runtime.snapshot().captureRange(sheetId, range(0, 3));
    expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange: range(1, 1, 2, 1), options: {...options, operation: "multiply"}})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns[1].calculatedFormula).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 8});
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})?.value).toEqual({kind: "number", value: 12});
  } finally {runtime.dispose();}
});
it("infers from an unchanged pasted formula while preserving destination formatting", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "=C1*3"}, {row: 1, col: 1, input: "=A2*3"}]});
    await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 1, format: {bold: true}}]});
    const source = runtime.snapshot().captureRange(sheetId, range(0, 3));
    expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange: range(1, 1), options})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns[1].calculatedFormula).toBe("=A2*3");
    expect(runtime.snapshot().format(sheetId, {row: 1, col: 1}).format?.bold).toBe(true);
  } finally {runtime.dispose();}
});
it("rolls back adjacent growth when final validation rejects Paste Special values", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "4"}]});
    await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [range(3, 0)], condition: {kind: "boolean"}, allowBlank: false, invalidBehavior: "reject",
    }});
    const source = runtime.snapshot().captureRange(sheetId, range(0, 3)), before = runtime.snapshot();
    let publications = 0; runtime.subscribe(() => publications++);
    expect(await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: sheetId, targetRange: range(3, 0), options: {...options, mode: "values"}}))
      .toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  } finally {runtime.dispose();}
});
