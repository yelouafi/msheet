import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

it.each(["range", "table"] as const)("preserves manually hidden matching rows through an active %s filter and recalculates visibility-sensitive formulas", async kind => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, sheetId = "sheet-1";
  const runtime = createWorkbookRuntime({...options, rows: 20, cols: 10}, () => {});
  const commit = async (command: WorkbookCommand) => {const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});};
  try {
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "7"},
      {row: 2, col: 0, input: "3"}, {row: 0, col: 2, input: "=SUBTOTAL(109,A2:A3)"}]});
    const range = {start: {row: 0, col: 0}, end: {row: 2, col: 0}};
    if (kind === "table") await commit({kind: "table.create", sheetId, name: "Amounts", ...range});
    const target = kind === "table" ? {kind, sheetId, tableId: "table-1"} : {kind, sheetId};
    await commit({kind: "filter.set", target, ...(kind === "range" ? {range, hasHeaders: true} : {}), criteria: {0: {type: "greaterThan", value: 5}}});
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
    const before = runtime.snapshot(), document = before.document(), adapter = new RuntimeWorkbookXlsxAdapter(options);
    expect(before.cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 0});
    const exported = await adapter.export(document), imported = await adapter.import(exported.bytes);
    expect(exported.diagnostics).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const reopened = loaded.runtime;
      expect(reopened.snapshot().document().sheets[sheetId].hiddenRows?.[1]).toBe(true);
      expect(reopened.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 0});
      expect(await reopened.execute({kind: "filter.remove", target: kind === "table" ? {kind: "table", sheetId, tableId: Object.keys(imported.document.tables)[0]} : target})).toMatchObject({status: "committed"});
      expect(reopened.snapshot().document().sheets[sheetId].hiddenRows?.[1]).toBe(true);
      expect(reopened.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 3});
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(before); expect(before.document()).toEqual(document);
  } finally {runtime.dispose();}
});

it("warns when the single XLSX row flag cannot retain both manual and filter hiding", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 5}, () => {}), sheetId = "sheet-1";
  try {
    for (const command of [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]},
      {kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, hasHeaders: true, criteria: {0: {type: "greaterThan", value: 5}}},
      {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]},
    ] satisfies WorkbookCommand[]) expect(await runtime.execute(command)).toMatchObject({status: "committed"});
    const adapter = new RuntimeWorkbookXlsxAdapter(), before = runtime.snapshot();
    const exported = await adapter.export(before.document());
    expect(exported.diagnostics).toContainEqual({severity: "warning", code: "dimensions-approximated", sheetName: "Sheet1",
      message: "Rows hidden both manually and by filters may lose their separate manual hiding state in XLSX."});
    const imported = await adapter.import(exported.bytes);
    expect(imported.document.results.filteredRows[sheetId][1]).toBe(true);
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it("recovers manual hiding when another sheet's restored visibility changes a filter formula", async () => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const runtime = createWorkbookRuntime({...options, rows: 10, cols: 5}, () => {});
  const commit = async (command: WorkbookCommand) => expect(await runtime.execute(command)).toMatchObject({status: "committed"});
  try {
    await commit({kind: "sheet.create", name: "Dependent"});
    const [sourceId, dependentId] = runtime.snapshot().document().sheetOrder;
    await commit({kind: "cells.write", sheetId: sourceId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "7"}]});
    await commit({kind: "cells.write", sheetId: dependentId, writes: [{row: 0, col: 0, input: "Visible amount"}, {row: 1, col: 0, input: "=SUBTOTAL(109,Sheet1!A2)"}]});
    const range = {start: {row: 0, col: 0}, end: {row: 1, col: 0}};
    await commit({kind: "filter.set", target: {kind: "range", sheetId: sourceId}, range, hasHeaders: true, criteria: {0: {type: "greaterThan", value: 5}}});
    await commit({kind: "sheet.setAxisVisibility", sheetId: sourceId, axis: "row", writes: [{index: 1, hidden: true}]});
    await commit({kind: "filter.set", target: {kind: "range", sheetId: dependentId}, range, hasHeaders: true, criteria: {0: {type: "lessThan", value: 5}}});
    await commit({kind: "sheet.setAxisVisibility", sheetId: dependentId, axis: "row", writes: [{index: 1, hidden: true}]});
    const before = runtime.snapshot(), adapter = new RuntimeWorkbookXlsxAdapter(options);
    expect(before.cell(dependentId, {row: 1, col: 0})?.value).toEqual({kind: "number", value: 0});
    const exported = await adapter.export(before.document());
    expect(exported.diagnostics).toEqual([]);
    const imported = await adapter.import(exported.bytes);
    expect(imported.document.sheets[sourceId].hiddenRows?.[1]).toBe(true);
    expect(imported.document.sheets[dependentId].hiddenRows?.[1]).toBe(true);
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(await loaded.runtime.execute({kind: "filter.remove", target: {kind: "range", sheetId: dependentId}})).toMatchObject({status: "committed"});
      expect(loaded.runtime.snapshot().document().sheets[dependentId].hiddenRows?.[1]).toBe(true);
      expect(loaded.runtime.snapshot().cell(dependentId, {row: 1, col: 0})?.value).toEqual({kind: "number", value: 0});
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
