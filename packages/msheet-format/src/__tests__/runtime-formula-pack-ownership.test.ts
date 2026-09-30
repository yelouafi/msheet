import {expect, it} from "vitest";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";

it("owns formula metadata at adapter construction rather than reading later caller mutations", async () => {
  const definition = {id: "custom", canonicalName: "CUSTOM", category: "test", impl: () => ({kind: "number" as const, value: 7})};
  const options = {formulaFunctionPacks: [{functions: [definition]}]};
  const runtime = createWorkbookRuntime(options, () => {}), adapter = new RuntimeMsheetFormatAdapter(options);
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=CUSTOM()"}]})).toMatchObject({status: "committed"});
    definition.impl = () => ({kind: "number", value: 99});
    definition.canonicalName = "CHANGED";
    options.formulaFunctionPacks[0].functions.length = 0;
    const exported = await adapter.export(runtime.snapshot().document());
    const imported = await adapter.import(exported.bytes), id = imported.document.sheetOrder[0];
    expect(imported.document.results.cells[id].find(cell => cell.row === 0 && cell.col === 0)?.data.value).toEqual({kind: "number", value: 7});
  } finally {runtime.dispose();}
});
