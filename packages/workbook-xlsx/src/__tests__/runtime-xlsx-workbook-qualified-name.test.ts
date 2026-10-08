import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

it.each(["Budget", "O'Brien Budget"])("retains explicit %s name resolution despite local shadowing", async workbookName => {
  const qualifier = "'" + workbookName.replaceAll("'", "''") + "'";
  const runtime = createWorkbookRuntime({settings: {workbookName}}, () => {});
  try {
    const sheetId = "sheet-1";
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "5"}, {row: 1, col: 0, input: "11"}]});
    await runtime.execute({kind: "name.setRange", name: "Rate", sheetId, start: {row: 0, col: 0}, scope: {kind: "workbook"}});
    await runtime.execute({kind: "name.setRange", name: "Rate", sheetId, start: {row: 1, col: 0}, scope: {kind: "worksheet", sheetId}});
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: `=${qualifier}!Rate`}, {row: 1, col: 1, input: "=Rate"}]})).status).toBe("committed");
    await runtime.execute({kind: "name.setRange", name: "_msheet_global_1", sheetId, start: {row: 1, col: 0}});
    await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 2, col: 1, input: `="${qualifier}!Rate"`}, {row: 3, col: 1, input: "=Other!Rate"},
    ]});
    const before = runtime.snapshot().document(), adapter = new RuntimeWorkbookXlsxAdapter({});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 5});
    const exported = await adapter.export(before), imported = await adapter.import(exported.bytes);
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 5});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 11});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 2, col: 1})?.value).toBe(`${qualifier}!Rate`);
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.input).toBe("=Other!Rate");
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.value).toMatchObject({kind: "error", type: "#NAME?"});
      expect(Object.values(imported.document.namedRanges).map(name => name.name)).toContain("_msheet_global_2");
      await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "17"}]});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 17});
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});
it("rewrites defined-name expressions, rule operands and table formulas consistently", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings: {workbookName: "Budget"}}, () => {}), sheetId = "sheet-1";
  const execute = async (command: Parameters<typeof runtime.execute>[0]) => expect(await runtime.execute(command)).toMatchObject({status: "committed"});
  try {
    await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "5"}, {row: 1, col: 0, input: "11"}, {row: 0, col: 3, input: "Value"}]});
    await execute({kind: "name.setRange", name: "Rate", sheetId, start: {row: 0, col: 0}});
    await execute({kind: "name.setRange", name: "Rate", sheetId, start: {row: 1, col: 0}, scope: {kind: "worksheet", sheetId}});
    await execute({kind: "name.setFormula", name: "DoubleRate", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=Budget!Rate*2"});
    await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "=Budget!DoubleRate"}]});
    const ranges = [{start: {row: 0, col: 1}, end: {row: 0, col: 1}}];
    await execute({kind: "conditionalFormat.create", sheetId, definition: {ranges, condition: {type: "formula", formula: "=Budget!Rate=5"}, format: {bold: true}}});
    await execute({kind: "dataValidation.create", sheetId, definition: {ranges, condition: {kind: "customFormula", formula: "=Budget!Rate>0", formulaAnchor: {row: 0, col: 1}}, allowBlank: true, invalidBehavior: "allow"}});
    await execute({kind: "table.create", sheetId, start: {row: 0, col: 3}, end: {row: 2, col: 3}, name: "Orders", hasHeaders: true});
    const table = Object.values(runtime.snapshot().document().tables)[0], columnId = table.columns[0].id;
    await execute({kind: "table.setColumnFormula", tableId: table.id, columnId, formula: "=Budget!Rate", overridePolicy: "replace"});
    await execute({kind: "table.setTotalsVisible", tableId: table.id, visible: true});
    await execute({kind: "table.setColumnTotal", tableId: table.id, columnId, total: {kind: "formula", formula: "=Budget!Rate*3"}});
    const before = runtime.snapshot().document(), adapter = new RuntimeWorkbookXlsxAdapter({}), exported = await adapter.export(before);
    expect(exported.diagnostics).toContainEqual({severity: "warning", code: "named-ranges", message: "Explicit workbook-qualified names were exported using auxiliary global defined names to preserve their binding."});
    const imported = await adapter.import(exported.bytes), loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 10});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 1, col: 3})?.value).toEqual({kind: "number", value: 5});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 3, col: 3})?.value).toEqual({kind: "number", value: 15});
      const sheet = imported.document.sheets[sheetId];
      expect(sheet.conditionalFormats?.[0].condition).toMatchObject({type: "formula", formula: expect.stringMatching(/^=_msheet_global_\d+=5$/)});
      expect(sheet.dataValidationRules?.[0].condition).toMatchObject({kind: "customFormula", formula: expect.stringMatching(/^=_msheet_global_\d+>0$/)});
      await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "7"}]});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 14});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 1, col: 3})?.value).toEqual({kind: "number", value: 7});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 3, col: 3})?.value).toEqual({kind: "number", value: 21});
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});
