import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
const sheetId = "sheet-1", tableId = "table-1";
it.each(["cells.clearContent", "cells.clearAll"] as const)("%s retires the last calculated followers and respects its formatting policy", async kind => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {});
  try {
    await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 1, input: "=1"});
    await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 1, format: {italic: true}}]});
    expect((await runtime.execute({kind, sheetId, ranges: [{start: {row: 1, col: 1}, end: {row: 2, col: 1}}]})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns[1].calculatedFormula).toBeUndefined();
    expect(runtime.snapshot().tables[tableId].columns[1].calculatedFormulaOverrides).toBeUndefined();
    const authored = runtime.snapshot().document().sheets[sheetId].cells.find(cell => cell.row === 1 && cell.col === 1);
    expect(authored?.data.format?.italic).toBe(kind === "cells.clearContent" ? true : undefined);
    expect((await runtime.execute({kind: "cells.edit", sheetId, row: 3, col: 0, input: "new"})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.input ?? "").toBe("");
  } finally {runtime.dispose();}
});
it("rejects a prohibited blank without publishing the cleared table definition", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {});
  try {
    await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 1, input: "=1"});
    await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}], condition: {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "literal", value: 0}}, allowBlank: false, invalidBehavior: "reject",
    }});
    const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
    expect(await runtime.execute({kind: "cells.clearContent", sheetId, ranges: [{start: {row: 1, col: 1}, end: {row: 2, col: 1}}]})).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  } finally {runtime.dispose();}
});
