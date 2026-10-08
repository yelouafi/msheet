import {expect, it} from "vitest";
import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {serializeRuntimeXlsxWorkbook} from "../runtime";

it("identifies historical named-formula loss without changing the source workbook", async () => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {}), sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {
    expect(await runtime.execute(command)).toMatchObject({status: "committed"});
  }
  try {
    for (const [row, name, headers, values] of [
      [1, "T", ["Amount", "Probe"], ["1", "2"]],
      [4, "U", ["Probe", "Amount"], ["2", "-1"]],
    ] as const) {
      await commit({kind: "cells.write", sheetId, writes: headers.flatMap((input, i) => [
        {row, col: i + 1, input}, {row: row + 1, col: i + 1, input: values[i]},
      ])});
      await commit({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 2}});
    }
    await commit({kind: "name.setFormula", sheetId, name: "CurrentAmount", baseCell: {row: 0, col: 0}, refersTo: "=[@Amount]"});
    await commit({kind: "cells.write", sheetId, writes: [
      {row: 2, col: 2, input: "=CurrentAmount"}, {row: 5, col: 1, input: "=CurrentAmount"},
    ]});
    expect((await serializeRuntimeXlsxWorkbook(runtime.snapshot().document())).warnings).toEqual([]);
    await commit({kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"});
    const before = runtime.snapshot(), document = before.document();
    expect(before.cell(sheetId, {row: 2, col: 2})?.value).toEqual({kind: "number", value: 1});
    expect(before.cell(sheetId, {row: 5, col: 1})?.value).toEqual({kind: "number", value: -1});
    const exported = await serializeRuntimeXlsxWorkbook(document);
    expect(exported.warnings).toEqual([{
      code: "named-ranges",
      message: 'Named formula "CurrentAmount" loses its historical caller-specific references in XLSX. Reopening or recalculating may change results or produce #REF! errors. Save as .msheet to preserve these references.',
    }]);
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document()).toEqual(document);
    await commit({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "7"}, {row: 5, col: 2, input: "3"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 2})?.value).toEqual({kind: "number", value: 7});
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 1})?.value).toEqual({kind: "number", value: 3});
  } finally {runtime.dispose();}
});
