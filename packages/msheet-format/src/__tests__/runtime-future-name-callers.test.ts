import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";

it("retains unused named-formula caller history across conversion, insertion, rename and native reopening", async () => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => expect(await runtime.execute(command)).toMatchObject({status: "committed"});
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
    await commit({kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"});
    await commit({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
    await commit({kind: "sheet.rename", sheetId, name: "Input Data"});
    const before = runtime.snapshot(), document = before.document(), adapter = new RuntimeMsheetFormatAdapter({});
    const exported = await adapter.export(document), imported = await adapter.import(exported.bytes);
    expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
    expect(imported.document).toEqual(document); expect(runtime.snapshot()).toBe(before);
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    const reopened = loaded.runtime;
    try {
      const initial = reopened.snapshot().document();
      const written = await reopened.execute({kind: "cells.write", sheetId, writes: [
        {row: 3, col: 2, input: "=CurrentAmount"}, {row: 6, col: 1, input: "=CurrentAmount"},
      ]});
      if (written.status !== "committed") throw Error(JSON.stringify(written));
      const values = () => [{row: 3, col: 2}, {row: 6, col: 1}].map(cell => reopened.snapshot().cell(sheetId, cell)?.value);
      expect(values()).toEqual([{kind: "number", value: 1}, {kind: "number", value: -1}]);
      const authored = reopened.snapshot().document();
      await reopened.restore(written.commit.history, "undo"); expect(reopened.snapshot().document()).toEqual(initial);
      await reopened.restore(written.commit.history, "redo"); expect(reopened.snapshot().document()).toEqual(authored);
      expect(await reopened.execute({kind: "cells.write", sheetId, writes: [
        {row: 3, col: 1, input: "7"}, {row: 6, col: 2, input: "3"},
      ]})).toMatchObject({status: "committed"});
      expect(values()).toEqual([{kind: "number", value: 7}, {kind: "number", value: 3}]);
      const edited = reopened.snapshot().document();
      expect((await adapter.import((await adapter.export(edited)).bytes)).document).toEqual(edited);
    } finally {reopened.dispose();}
  } finally {runtime.dispose();}
});
