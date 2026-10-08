import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

it.each(["=_MSHEET_GLOBAL_1", '=INDIRECT("_msheet_global_1")'])("does not bind an existing unresolved reference %s during export", async formula => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const runtime = createWorkbookRuntime({...options, settings: {workbookName: "Budget"}}, () => {}), sheetId = "sheet-1";
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "5"}]});
    await runtime.execute({kind: "name.setRange", name: "Rate", sheetId, start: {row: 0, col: 0}});
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 1, input: "=Budget!Rate"}, {row: 1, col: 1, input: formula},
    ]})).status).toBe("committed");
    const before = runtime.snapshot().document(), error = runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value;
    expect(error).toMatchObject({kind: "error"});
    const adapter = new RuntimeWorkbookXlsxAdapter(options), exported = await adapter.export(before), imported = await adapter.import(exported.bytes);
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual(error);
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.input).toBe(formula);
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 5});
      expect(Object.values(imported.document.namedRanges).map(name => name.name)).toContain("_msheet_global_2");
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});
it("does not bind an unresolved name when exporting a multi-area hyperlink", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), sheetId = "sheet-1";
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "5"}, {row: 1, col: 0, input: "11"}, {row: 0, col: 1, input: "=_msheet_link_1"}, {row: 1, col: 1, input: "Jump"}]});
    expect((await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 1, col: 1, hyperlink: {
      kind: "range", sheetId, areas: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
    }}]})).status).toBe("committed");
    const before = runtime.snapshot().document(), error = runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value;
    expect(error).toMatchObject({kind: "error", type: "#NAME?"});
    const adapter = new RuntimeWorkbookXlsxAdapter({}), exported = await adapter.export(before), imported = await adapter.import(exported.bytes);
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual(error);
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.hyperlink).toBeDefined();
      expect(Object.values(imported.document.namedRanges).map(name => name.name)).toContain("_msheet_link_2");
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});
