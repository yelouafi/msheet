import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {createWorkbookFileFormats} from "../workbook-file-formats";

it("captures the same numeric methods for immediate native and deferred XLSX adapters", async () => {
  const numericBackend = {...numberBackend, add: (a: Parameters<typeof numberBackend.add>[0], b: Parameters<typeof numberBackend.add>[1]) => numberBackend.fromNumber(a.value + b.value + 10)};
  const runtime = createWorkbookRuntime({numericBackend}, () => {}), formats = createWorkbookFileFormats({numericBackend});
  numericBackend.add = numberBackend.add;
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+2"}]});
    for (const format of ["msheet", "xlsx"] as const) {
      const adapter = await formats(format), exported = await adapter.export(runtime.snapshot().document());
      const imported = await adapter.import(exported.bytes), id = imported.document.sheetOrder[0];
      expect(imported.document.results.cells[id].find(cell => cell.row === 0 && cell.col === 0)?.data.value).toEqual({kind: "number", value: 13});
      expect(await formats(format)).toBe(adapter);
    }
  } finally {runtime.dispose();}
});

it("retains formula implementations captured before either adapter is requested", async () => {
  const definition = {id: "custom", canonicalName: "CUSTOM", category: "test", impl: () => ({kind: "number" as const, value: 7})};
  const packs = [{functions: [definition]}];
  const runtime = createWorkbookRuntime({formulaFunctionPacks: packs}, () => {});
  const formats = createWorkbookFileFormats({formulaFunctionPacks: packs});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=CUSTOM()"}]})).toMatchObject({status: "committed"});
    definition.impl = () => ({kind: "number", value: 99});
    for (const format of ["msheet", "xlsx"] as const) {
      const adapter = await formats(format);
      const exported = await adapter.export(runtime.snapshot().document());
      const imported = await adapter.import(exported.bytes), id = imported.document.sheetOrder[0];
      expect(imported.document.results.cells[id].find(cell => cell.row === 0 && cell.col === 0)?.data.value).toEqual({kind: "number", value: 7});
    }
  } finally {runtime.dispose();}
});
