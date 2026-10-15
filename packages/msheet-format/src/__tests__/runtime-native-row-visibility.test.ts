import {gzipNativeTestFile, readNativeTestFile} from "./helpers/native-test-file";
import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";

it.each(["range", "table"] as const)("retains independent manual and %s filter hiding and recalculates from the retained filter seed", async kind => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, sheetId = "sheet-1";
  const runtime = createWorkbookRuntime({...options, rows: 10, cols: 5}, () => {});
  const commit = async (command: WorkbookCommand) => expect(await runtime.execute(command)).toMatchObject({status: "committed"});
  try {
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "7"},
      {row: 2, col: 0, input: "3"}, {row: 0, col: 2, input: "=SUBTOTAL(109,A2:A3)"}]});
    const range = {start: {row: 0, col: 0}, end: {row: 2, col: 0}};
    if (kind === "table") await commit({kind: "table.create", sheetId, name: "Amounts", ...range});
    const target = kind === "table" ? {kind, sheetId, tableId: "table-1"} : {kind, sheetId};
    await commit({kind: "filter.set", target, ...(kind === "range" ? {range, hasHeaders: true} : {}), criteria: {0: {type: "greaterThan", value: 5}}});
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}, {index: 2, hidden: true}]});
    const before = runtime.snapshot(), document = before.document(), adapter = new RuntimeMsheetFormatAdapter(options);
    expect(document.sheets[sheetId].hiddenRows).toEqual({1: true, 2: true});
    expect(document.results.filteredRows[sheetId]).toEqual({2: true});
    const exported = await adapter.export(document), imported = await adapter.import(exported.bytes);
    expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
    expect(imported.document).toEqual(document);
    const envelope = JSON.parse(await readNativeTestFile(exported.bytes));
    envelope.document.results.filteredRows[sheetId] = {};
    const replayed = await adapter.import(await gzipNativeTestFile(JSON.stringify(envelope)));
    expect(replayed.document.results.filteredRows[sheetId]).toEqual({2: true});
    expect(replayed.document).toEqual(document);
    // The strict full-document oracle still detects both visibility and value drift.
    for (const corrupt of ["filter", "subtotal"] as const) {
      const stale = JSON.parse(JSON.stringify(document));
      if (corrupt === "filter") stale.results.filteredRows[sheetId] = {};
      else stale.results.cells[sheetId].find((cell: {row: number; col: number}) => cell.row === 0 && cell.col === 2).data.value = {kind: "number", value: 10};
      await expect(adapter.export(stale)).rejects.toMatchObject({code: "invalid-document"});
    }
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(await loaded.runtime.execute({kind: "filter.remove", target})).toMatchObject({status: "committed"});
      const after = loaded.runtime.snapshot();
      expect(after.document().sheets[sheetId].hiddenRows).toEqual({1: true, 2: true});
      expect(after.cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 0});
      expect((await adapter.import((await adapter.export(after.document())).bytes)).document).toEqual(after.document());
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(before); expect(before.document()).toEqual(document);
  } finally {runtime.dispose();}
});
