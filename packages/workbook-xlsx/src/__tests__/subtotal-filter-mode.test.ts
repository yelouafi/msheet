import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

it("round trips T3 SUBTOTAL D=17 E=17 with filter and manual hiding", async () => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const runtime = createWorkbookRuntime(options, () => {}), sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {expect(await runtime.execute(command)).toMatchObject({status: "committed"});}
  try {
    await commit({kind: "cells.write", sheetId, writes: [
      ...[["K", "T"], ["1", "x"], ["2", "y"], ["4", "x"], ["8", "y"], ["16", "x"]]
        .flatMap((row, r) => row.map((input, col) => ({row: r, col, input}))),
      {row: 7, col: 0, input: "100"},
      {row: 0, col: 3, input: "=SUBTOTAL(9,A2:A6)"}, {row: 0, col: 4, input: "=SUBTOTAL(9,A2:A8)"},
    ]});
    await commit({kind: "filter.set", target: {kind: "range", sheetId}, hasHeaders: true,
      range: {start: {row: 0, col: 0}, end: {row: 5, col: 1}}, criteria: {1: {type: "equals", value: "x"}}});
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 3, hidden: true}, {index: 7, hidden: true}]});
    expect([3, 4].map(col => runtime.snapshot().cell(sheetId, {row: 0, col})?.value)).toEqual([{kind: "number", value: 17}, {kind: "number", value: 17}]);
    const adapter = new RuntimeWorkbookXlsxAdapter(options);
    const exported = await adapter.export(runtime.snapshot().document()), imported = await adapter.import(exported.bytes);
    expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const id = imported.document.sheetOrder[0];
      expect(Object.values(imported.document.sheets[id].filters ?? {})).toHaveLength(1);
      // XLSX has one hidden bit: the adapter attributes body hides to the snapshot.
      expect(loaded.runtime.snapshot().sheet(id).filteredRows).toEqual({2: true, 3: true, 4: true});
      expect(loaded.runtime.snapshot().sheet(id).hiddenRows).toEqual({7: true});
      expect([3, 4].map(col => loaded.runtime.snapshot().cell(id, {row: 0, col})?.value)).toEqual([{kind: "number", value: 17}, {kind: "number", value: 17}]);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
