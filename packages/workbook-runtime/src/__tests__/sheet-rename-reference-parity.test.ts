import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const source = "sheet-1", report = "sheet-2";
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  expect((await runtime.execute({kind: "sheet.rename", sheetId: source, name: "Inputs"})).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.create", name: "Report"})).status).toBe("committed");
  return runtime;
}
it("rewrites sheet-qualified conditional-format formulas with exact rename history", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: report, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
      condition: {type: "formula", formula: "=Inputs!A1>0"}, format: {bgColor: "#dcfce7"},
    }})).status).toBe("committed");
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "sheet.rename", sheetId: source, name: "Input Data"});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected rename");
    expect(runtime.snapshot().document().sheets[report].conditionalFormats?.[0].condition).toEqual({type: "formula", formula: "='Input Data'!A1>0"});
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it("rewrites durable table formulas for existing rows and ordinary-edit row growth after reload", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId: source, writes: [{row: 0, col: 0, input: "10"}]});
    await runtime.execute({kind: "cells.write", sheetId: report, writes: [
      {row: 0, col: 0, input: "Item"}, {row: 0, col: 1, input: "Derived"},
      {row: 1, col: 0, input: "One"}, {row: 2, col: 0, input: "Two"},
    ]});
    expect((await runtime.execute({kind: "table.create", sheetId: report, name: "RenameTable", hasHeaders: true,
      start: {row: 0, col: 0}, end: {row: 2, col: 1}})).status).toBe("committed");
    const tableId = "table-1", columnId = runtime.snapshot().tables[tableId].columns[1].id;
    expect((await runtime.execute({kind: "cells.edit", sheetId: report, row: 1, col: 1, input: "=Inputs!$A$1"})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.setColumnTotal", tableId, columnId, total: {kind: "formula", formula: "=Inputs!$A$1"}})).status).toBe("committed");
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    const next = loaded.runtime;
    try {
      for (const row of [1, 2]) expect(next.snapshot().cell(report, {row, col: 1})?.input).toBe("=Inputs!$A$1");
      expect(next.snapshot().tables[tableId].columns[1]).toMatchObject({calculatedFormula: "=Inputs!$A$1", total: {customFormula: "=Inputs!$A$1"}});
      const before = next.snapshot().document();
      const result = await next.execute({kind: "sheet.rename", sheetId: source, name: "Input Data"});
      expect(result.status).toBe("committed");
      if (result.status !== "committed") throw new Error("Expected rename");
      for (const row of [1, 2]) {
        expect(next.snapshot().cell(report, {row, col: 1})?.input).toBe("='Input Data'!$A$1");
        expect(next.snapshot().cell(report, {row, col: 1})?.value).toEqual({kind: "number", value: 10});
      }
      expect(next.snapshot().tables[tableId].columns[1]).toMatchObject({calculatedFormula: "='Input Data'!$A$1", total: {customFormula: "='Input Data'!$A$1"}});
      const after = next.snapshot().document();
      await next.restore(result.commit.history, "undo"); expect(next.snapshot().document()).toEqual(before);
      await next.restore(result.commit.history, "redo"); expect(next.snapshot().document()).toEqual(after);
      expect((await next.execute({kind: "cells.edit", sheetId: report, row: 3, col: 0, input: "Three"})).status).toBe("committed");
      expect(next.snapshot().tables[tableId].range.end).toEqual({row: 3, col: 1});
      expect(next.snapshot().cell(report, {row: 3, col: 1})?.input).toBe("='Input Data'!$A$1");
      expect(next.snapshot().cell(report, {row: 3, col: 1})?.value).toEqual({kind: "number", value: 10});
    } finally {next.dispose();}
  } finally {runtime.dispose();}
});
