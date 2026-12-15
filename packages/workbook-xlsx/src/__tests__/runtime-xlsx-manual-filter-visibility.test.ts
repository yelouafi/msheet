import {readSheetFilteredRows} from "@msheet/workbook-runtime";
import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

it.each(["range", "table"] as const)("assigns hidden body rows to the snapshot of an active %s filter and recalculates visibility-sensitive formulas", async kind => {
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
      expect(reopened.snapshot().document().sheets[sheetId].hiddenRows?.[1]).toBeUndefined();
      expect(reopened.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 0});
      expect(await reopened.execute({kind: "filter.remove", target: kind === "table" ? {kind: "table", sheetId, tableId: Object.keys(imported.document.tables)[0]} : target})).toMatchObject({status: "committed"});
      expect(reopened.snapshot().document().sheets[sheetId].hiddenRows?.[1]).toBeUndefined();
      expect(reopened.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 10});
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
    expect(readSheetFilteredRows(imported.document, sheetId)[1]).toBe(true);
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it("preserves cross-sheet hidden flags as independent snapshots", async () => {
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
    expect(imported.document.sheets[sourceId].hiddenRows?.[1]).toBeUndefined();
    expect(imported.document.sheets[dependentId].hiddenRows?.[1]).toBeUndefined();
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(await loaded.runtime.execute({kind: "filter.remove", target: {kind: "range", sheetId: dependentId}})).toMatchObject({status: "committed"});
      expect(loaded.runtime.snapshot().document().sheets[dependentId].hiddenRows?.[1]).toBeUndefined();
      expect(loaded.runtime.snapshot().cell(dependentId, {row: 1, col: 0})?.value).toEqual({kind: "number", value: 0});
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it.each(["range", "table"] as const)("imports stale %s hidden flags as snapshots and round-trips the manual union", async kind => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 3}, () => {}), sheetId = "sheet-1";
  try {
    const range = {start: {row: 0, col: 0}, end: {row: 2, col: 0}};
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "7"}, {row: 2, col: 0, input: "3"}]});
    if (kind === "table") await runtime.execute({kind: "table.create", sheetId, ...range});
    await runtime.execute({kind: "filter.set", target: kind === "range" ? {kind, sheetId} : {kind, sheetId, tableId: "table-1"},
      ...(kind === "range" ? {range} : {}), criteria: {0: {type: "greaterThan", value: 5}}});
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "1"}, {row: 2, col: 0, input: "9"}]});
    await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 8, hidden: true}]});
    const adapter = new RuntimeWorkbookXlsxAdapter();
    const first = await adapter.import((await adapter.export(runtime.snapshot().document())).bytes);
    const second = await adapter.import((await adapter.export(first.document)).bytes);
    for (const document of [first.document, second.document]) {
      expect(readSheetFilteredRows(document, sheetId)).toEqual({2: true});
      expect(document.sheets[sheetId].hiddenRows).toEqual({8: true});
      const loaded = loadWorkbookRuntime(document, {}, () => {});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw Error(loaded.message);
      try {
        expect([1, 2].map(row => loaded.runtime.snapshot().cell(sheetId, {row, col: 0})?.value))
          .toEqual([{kind: "number", value: 1}, {kind: "number", value: 9}]);
      } finally {loaded.runtime.dispose();}
    }
  } finally {runtime.dispose();}
});

it("keeps hidden flags manual when a filter criterion cannot be represented", async () => {
  const {writeXlsx} = await import("@msheet/xlsx");
  const bytes = await writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: false, styles: [{}], sheets: [{
    name: "Generated", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0, columns: [],
    rows: [{index: 2, hidden: true}, {index: 8, hidden: true}], merges: [],
    cells: [{row: 0, col: 0, value: {kind: "string", value: "Label"}}, {row: 1, col: 0, value: {kind: "string", value: "ab"}},
      {row: 2, col: 0, value: {kind: "string", value: "xy"}}],
    autoFilter: {range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, columns: [
      {col: 0, criterion: {kind: "custom", join: "and", criteria: [{operator: "equal", value: "a?"}]}},
    ]},
  }]});
  const imported = await new RuntimeWorkbookXlsxAdapter().import(bytes);
  expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({2: true, 8: true});
  expect(readSheetFilteredRows(imported.document, "sheet-1")).toEqual({});
  expect(imported.document.sheets["sheet-1"].filters?.default.criteria).toEqual({});
  expect(imported.diagnostics).toEqual([{severity: "warning", code: "tables-and-filters", sheetName: "Generated",
    message: "Filter on Generated!A1:A3 uses criteria msheet cannot represent (column A: unsupported wildcards). Rows Excel hid stay hidden, but msheet will not re-evaluate those criteria. Changing or removing this filter unhides them. SUBTOTAL counts manually hidden rows because the sheet is not in filter mode."}]);
});

async function generatedOwnerFile(unsupported: boolean, hiddenCount = 1) {
  const {writeXlsx} = await import("@msheet/xlsx");
  const endRow = hiddenCount + 1;
  const tableRange = {start: {row: 0, col: 2}, end: {row: endRow, col: 2}};
  return writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: false, styles: [{}], sheets: [{
    name: "GeneratedOwners", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0, columns: [],
    rows: Array.from({length: hiddenCount}, (_, i) => ({index: i + 2, hidden: true})), merges: [],
    cells: [{row: 0, col: 0, value: {kind: "string", value: "Range"}}, {row: 0, col: 2, value: {kind: "string", value: "Table"}},
      {row: 1, col: 0, value: {kind: "string", value: "x"}}, {row: 1, col: 2, value: {kind: "string", value: "ab"}}],
    autoFilter: {range: {start: {row: 0, col: 0}, end: {row: endRow, col: 2}}, columns: [{col: 0, criterion: {kind: "values", values: ["x"], includeBlank: false}}]},
    tables: [{id: 1, name: "GeneratedTable", range: tableRange, hasHeaders: true, showTotals: false, showFilterButtons: true,
      columns: [{id: 1, name: "Table"}], style: {firstColumn: false, lastColumn: false, bandedRows: false, bandedColumns: false},
      autoFilter: {range: tableRange, columns: [{col: 2, criterion: unsupported ? {kind: "custom", join: "and", criteria: [{operator: "equal", value: "a?"}]} : {kind: "values", values: ["ab"], includeBlank: false}}]},
    }],
  }]});
}
it("imports a headerless table without a filter and retains manual hidden-row fallback", async () => {
  const {createOoxmlPackage, readOoxmlArchive, writeOoxmlArchive} = await import("@msheet/ooxml");
  const parts = new Map((await readOoxmlArchive(await generatedOwnerFile(false))).parts);
  const path = "xl/tables/table1.xml", xml = new TextDecoder().decode(parts.get(path));
  parts.set(path, new TextEncoder().encode(xml.replace('headerRowCount="1"', 'headerRowCount="0"')));
  const imported = await new RuntimeWorkbookXlsxAdapter().import(await writeOoxmlArchive(createOoxmlPackage(parts)));
  const document = imported.document;
  expect(Object.keys(document.tables)).toEqual(["xlsx-table-1-1"]);
  expect(document.tables["xlsx-table-1-1"].hasHeaders).toBe(false);
  expect(document.tables["xlsx-table-1-1"].filter).toBeUndefined();
  expect(document.sheets["sheet-1"].hiddenRows).toEqual({2: true});
  expect(document.sheets["sheet-1"].filters?.default.hiddenRows).toEqual({2: true});
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().document()).toEqual(document);} finally {loaded.runtime.dispose();}
});
it("F4 unsupported table body keeps manual fallback shared with a representable worksheet owner", async () => {
  const imported = await new RuntimeWorkbookXlsxAdapter().import(await generatedOwnerFile(true));
  const document = imported.document, sheetId = "sheet-1";
  expect(document.sheets[sheetId].filters?.default.hiddenRows).toEqual({2: true});
  expect(document.sheets[sheetId].hiddenRows).toEqual({2: true});
  expect(Object.values(document.tables)).toHaveLength(1);
  expect(Object.values(document.tables)[0].filter).toBeUndefined();
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect((await loaded.runtime.execute({kind: "filter.remove", target: {kind: "range", sheetId}})).status).toBe("committed");
    expect(loaded.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
    expect(loaded.runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({});
  } finally {loaded.runtime.dispose();}
});
it.each(["range", "table"] as const)("F8 overlapping representable bodies retain both snapshots after clearing the %s owner", async kind => {
  const imported = await new RuntimeWorkbookXlsxAdapter().import(await generatedOwnerFile(false));
  const document = imported.document, sheetId = "sheet-1";
  expect(document.sheets[sheetId].filters?.default.hiddenRows).toEqual({2: true});
  expect(Object.values(document.tables)).toHaveLength(1);
  const table = Object.values(document.tables)[0];
  expect(table.filter?.hiddenRows).toEqual({2: true});
  expect(document.sheets[sheetId].hiddenRows).toEqual({});
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect((await loaded.runtime.execute({kind: "filter.remove", target: kind === "range" ? {kind, sheetId} : {kind, sheetId, tableId: table.id}})).status).toBe("committed");
    expect(loaded.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({2: true});
    expect(loaded.runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({});
    const after = loaded.runtime.snapshot().document();
    expect(kind === "range" ? after.tables[table.id].filter?.hiddenRows : after.sheets[sheetId].filters?.default.hiddenRows).toEqual({2: true});
  } finally {loaded.runtime.dispose();}
});
it("F3 tall generated filtered sheet attributes 20000 exact flags within 12 seconds", async () => {
  const bytes = await generatedOwnerFile(false, 20_000);
  const start = performance.now();
  const imported = await new RuntimeWorkbookXlsxAdapter().import(bytes);
  expect(performance.now() - start).toBeLessThan(12_000);
  const sheet = imported.document.sheets["sheet-1"];
  expect(sheet.hiddenRows).toEqual({});
  const expected = Object.fromEntries(Array.from({length: 20_000}, (_, i) => [i + 2, true]));
  expect(sheet.filters?.default.hiddenRows).toEqual(expected);
  expect(Object.values(imported.document.tables)).toHaveLength(1);
  expect(Object.values(imported.document.tables)[0].filter?.hiddenRows).toEqual(expected);
}, 60_000);
it("F3 cancellation inside hidden-row attribution stops import", async () => {
  const {prepareRuntimeXlsxWorkbook} = await import("../runtime-xlsx-import");
  const bytes = await generatedOwnerFile(false, 2048);
  let phase = "", attributionCheckpoints = 0;
  const cancelled = new Error("cancelled during attribution");
  await expect(prepareRuntimeXlsxWorkbook(bytes, {}, undefined, {
    onProgress: name => {phase = name;},
    yieldControl: async () => {
      if (phase === "attributeFilterVisibility" && ++attributionCheckpoints === 2) throw cancelled;
    },
  })).rejects.toThrow("cancelled during attribution");
});

it("F3 attribution uses linear materialization work for 20000 flags", async () => {
  const {planAttributeFilterRows} = await import("../runtime-xlsx-filter-snapshots");
  const {createCalculationBudget, resolveCalculationLimits} = await import("@msheet/workbook-runtime");
  const budget = createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 40_000, maxExpressionSteps: 40_000, maxCellReads: 20_000}));
  const filters = [{hiddenRows: {}}, {hiddenRows: {}}];
  const manual = {};
  const plan = planAttributeFilterRows(Array.from({length: 20_000}, (_, i) => ({index: i + 2, hidden: true})),
    filters.map(filter => ({filter, complete: true, top: 1, bottom: 20_001})), manual, budget);
  while (!plan.next().done) { /* Resume the import's cooperative attribution plan. */ }
  expect(budget.remaining("maxMaterializedCells")).toBe(0);
  expect(budget.remaining("maxExpressionSteps")).toBe(0);
  expect(budget.remaining("maxCellReads")).toBe(0);
  const expected = Object.fromEntries(Array.from({length: 20_000}, (_, i) => [i + 2, true]));
  expect(filters.map(filter => filter.hiddenRows)).toEqual([expected, expected]);
  expect(manual).toEqual({});
});

it("fallback import is evaluated by msheet and its body manual flags clear on filter.set", async () => {
  const {writeXlsx} = await import("@msheet/xlsx");
  const bytes = await writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: false, styles: [{}], sheets: [{
    name: "GeneratedPartialFilter", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0, columns: [], merges: [],
    rows: [{index: 1, hidden: true}],
    cells: [{row: 0, col: 0, value: {kind: "string", value: "K"}}, {row: 0, col: 1, value: {kind: "string", value: "T"}},
      {row: 1, col: 0, value: {kind: "string", value: "x"}}, {row: 2, col: 0, value: {kind: "string", value: "y"}}],
    autoFilter: {range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, columns: [
      {col: 0, criterion: {kind: "values", values: ["x"], includeBlank: false}},
      {col: 1, criterion: {kind: "custom", join: "and", criteria: [{operator: "equal", value: "a?"}]}},
    ]},
  }]});
  const imported = await new RuntimeWorkbookXlsxAdapter().import(bytes);
  expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({1: true});
  expect(imported.document.sheets["sheet-1"].filters?.default.hiddenRows).toEqual({});
  expect(imported.diagnostics).toEqual([{severity: "warning", code: "tables-and-filters", sheetName: "GeneratedPartialFilter",
    message: "Filter on GeneratedPartialFilter!A1:B3 uses criteria msheet cannot represent (column B: unsupported wildcards). Rows Excel hid stay hidden, but msheet will not re-evaluate those criteria. Reapplying, changing or removing this filter unhides them; only the remaining criteria are then evaluated."}]);
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect((await loaded.runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"},
      criteria: {0: {type: "oneOf", values: ["x"]}}})).status).toBe("committed");
    const after = loaded.runtime.snapshot();
    expect(after.sheet("sheet-1").hiddenRows).toEqual({});
    expect(after.sheet("sheet-1").filteredRows).toEqual({2: true});
    expect(after.document().sheets["sheet-1"].filters?.default.hiddenRows).toEqual({2: true});
    expect(Object.keys(after.document().tables)).toEqual([]);
    expect([1, 2].map(row => after.cell("sheet-1", {row, col: 0})?.value)).toEqual(["x", "y"]);
  } finally {loaded.runtime.dispose();}
});
