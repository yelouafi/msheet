import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";

it.each(["conditional-format", "data-validation", "named-formula"] as const)("retains caller-specific %s conversion bindings through native bytes and later edits", async kind => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {}), sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {expect(await runtime.execute(command)).toMatchObject({status: "committed"});}
  try {
    for (const [row, name, headers, values] of [[1, "T", ["Amount", "Probe"], ["1", "2"]], [4, "U", ["Probe", "Amount"], ["2", "-1"]]] as const) {
      await commit({kind: "cells.write", sheetId, writes: headers.flatMap((input, i) => [{row, col: i + 1, input}, {row: row + 1, col: i + 1, input: values[i]}])});
      await commit({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 2}});
    }
    const ranges = [2, 5].map(row => ({start: {row, col: 1}, end: {row, col: 2}}));
    if (kind === "named-formula") {
      await commit({kind: "name.setFormula", sheetId, name: "CurrentAmount", baseCell: {row: 0, col: 0}, refersTo: "=[@Amount]"});
      await commit({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "=CurrentAmount"}, {row: 5, col: 1, input: "=CurrentAmount"}]});
    } else await commit(kind === "conditional-format"
      ? {kind: "conditionalFormat.create", sheetId, definition: {ranges, condition: {type: "formula", formula: "=[@Amount]>0"}, format: {italic: true}}}
      : {kind: "dataValidation.create", sheetId, definition: {ranges, condition: {kind: "customFormula", formula: "=[@Amount]>0", formulaAnchor: ranges[0].start}, allowBlank: false, invalidBehavior: "reject"}});
    await commit({kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"});
    const document = runtime.snapshot().document(), adapter = new RuntimeMsheetFormatAdapter({});
    const exported = await adapter.export(document), imported = await adapter.import(exported.bytes);
    expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
    expect(imported.document).toEqual(document);
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const reopened = loaded.runtime;
      if (kind === "conditional-format") {
        expect(reopened.snapshot().format(sheetId, {row: 2, col: 2}).format?.italic).toBe(true);
        expect(reopened.snapshot().format(sheetId, {row: 5, col: 1}).format?.italic).not.toBe(true);
      } else if (kind === "named-formula") {
        expect(reopened.snapshot().cell(sheetId, {row: 2, col: 2})?.value).toEqual({kind: "number", value: 1});
        expect(reopened.snapshot().cell(sheetId, {row: 5, col: 1})?.value).toEqual({kind: "number", value: -1});
      } else {
        const before = reopened.snapshot();
        expect(await reopened.execute({kind: "cells.write", sheetId, writes: [{row: 5, col: 1, input: "9"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
        expect(reopened.snapshot()).toBe(before);
      }
      expect(await reopened.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "7"}, {row: 5, col: 2, input: "3"}]})).toMatchObject({status: "committed"});
      if (kind === "conditional-format") expect(reopened.snapshot().format(sheetId, {row: 5, col: 1}).format?.italic).toBe(true);
      else if (kind === "named-formula") {
        expect(reopened.snapshot().cell(sheetId, {row: 2, col: 2})?.value).toEqual({kind: "number", value: 7});
        expect(reopened.snapshot().cell(sheetId, {row: 5, col: 1})?.value).toEqual({kind: "number", value: 3});
      } else expect(await reopened.execute({kind: "cells.write", sheetId, writes: [{row: 5, col: 1, input: "9"}]})).toMatchObject({status: "committed"});
      const edited = reopened.snapshot().document();
      expect((await adapter.import((await adapter.export(edited)).bytes)).document).toEqual(edited);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
