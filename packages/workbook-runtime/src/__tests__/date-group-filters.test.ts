import {expect, it, vi} from "vitest";
import * as authoredFormats from "../features/authored-format-base";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import type {WorksheetFilterCriterion} from "@msheet/core/types";

const sheetId = "sheet-1";
const target = {kind: "range" as const, sheetId};
const range = {start: {row: 0, col: 0}, end: {row: 3, col: 1}};
const march: WorksheetFilterCriterion = {type: "oneOf", values: [], dateGroups: [{grouping: "month", year: 2024, month: 3}]};
async function commit(runtime: ReturnType<typeof createWorkbookRuntime>, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result;
}
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 8, cols: 3}, error => {throw error;});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [
    {row: 1, col: 0, input: "45366"}, {row: 2, col: 0, input: "45397"}, {row: 3, col: 0, input: "45367"},
    {row: 1, col: 1, input: "yes"}, {row: 2, col: 1, input: "yes"}, {row: 3, col: 1, input: "no"},
  ]});
  await commit(runtime, {kind: "cells.formatRanges", sheetId,
    ranges: [{start: {row: 0, col: 0}, end: {row: 1048575, col: 0}}], format: {displayFormat: "m/d/yyyy"}});
  return runtime;
}

it("matches dates whose only date format comes from a column", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "filter.set", target, range, criteria: {0: march}});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({2: true});
    expect(runtime.snapshot().document().sheets[sheetId].columnFormats).toEqual([{start: 0, end: 0, format: {displayFormat: "m/d/yyyy"}}]);
    expect(runtime.snapshot().document().sheets[sheetId].cells.find(cell => cell.row === 1 && cell.col === 0)?.data.format).toBeUndefined();
  } finally {runtime.dispose();}
});

it.each(["range", "table"] as const)("changes only a group field and restores the exact %s groups through history and strict reload", async kind => {
  const runtime = await fixture();
  try {
    if (kind === "table") await commit(runtime, {kind: "table.create", sheetId, ...range});
    const owner = kind === "range" ? target : {kind, sheetId, tableId: "table-1"};
    await commit(runtime, {kind: "filter.set", target: owner, ...(kind === "range" ? {range} : {}), criteria: {0: march}});
    const before = runtime.snapshot().document();
    const april: WorksheetFilterCriterion = {type: "oneOf", values: [], dateGroups: [{grouping: "month", year: 2024, month: 4}]};
    const result = await commit(runtime, {kind: "filter.set", target: owner, criteria: {0: april}});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({1: true, 3: true});
    const after = runtime.snapshot().document();
    expect(await runtime.restore(result.commit.history, "undo")).toMatchObject({status: "committed"});
    expect(runtime.snapshot().document()).toEqual(before);
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({2: true});
    expect(await runtime.restore(result.commit.history, "redo")).toMatchObject({status: "committed"});
    expect(runtime.snapshot().document()).toEqual(after);
    // Preserve stored order and mixed values, rather than normalizing groups.
    const mixed: WorksheetFilterCriterion = {type: "oneOf", values: [45366], includeBlank: false,
      dateGroups: [{grouping: "month", year: 2024, month: 4}, {grouping: "day", year: 1900, month: 2, day: 29}]};
    const mixedResult = await commit(runtime, {kind: "filter.set", target: owner, criteria: {0: mixed}});
    const saved = runtime.snapshot().document();
    expect(kind === "range" ? saved.sheets[sheetId].filters?.default.criteria : saved.tables["table-1"].filter?.criteria).toEqual({0: mixed});
    expect(await runtime.restore(mixedResult.commit.history, "undo")).toMatchObject({status: "committed"});
    expect(runtime.snapshot().document()).toEqual(after);
    expect(await runtime.restore(mixedResult.commit.history, "redo")).toMatchObject({status: "committed"});
    expect(runtime.snapshot().document()).toEqual(saved);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(saved)), {}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(saved);
      expect(loaded.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({1: true, 3: true});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("Reapply moves edited rows in and out of a month group", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "filter.set", target, range, criteria: {0: march}});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "45397"}, {row: 2, col: 0, input: "45366"}]});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({2: true});
    await commit(runtime, {kind: "filter.reapply", target});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({1: true});
    expect(runtime.snapshot().document().sheets[sheetId].filters?.default.criteria).toEqual({0: march});
  } finally {runtime.dispose();}
});

it("a group on a new column incrementally preserves stale exclusions and manual hides", async () => {
  const runtime = await fixture();
  try {
    const yes = {type: "equals" as const, value: "yes"};
    await commit(runtime, {kind: "filter.set", target, range, criteria: {1: yes}});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 3, col: 1, input: "yes"}]});
    await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: true}]});
    await commit(runtime, {kind: "filter.set", target, criteria: {1: yes, 0: march}});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({3: true});
    expect(runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({2: true});
    await commit(runtime, {kind: "filter.set", target, criteria: {1: yes,
      0: {type: "oneOf", values: [], dateGroups: [{grouping: "month", year: 2024, month: 4}]}}});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({1: true, 3: true});
    expect(runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({});
  } finally {runtime.dispose();}
});

const fields = ["year", "month", "day", "hour", "minute", "second"] as const;
const complete = {grouping: "second", year: 2024, month: 3, day: 15, hour: 12, minute: 30, second: 45};
const invalidGroups: {label: string; dateGroups: unknown}[] = [
  {label: "hole only", dateGroups: Array(1)},
  {label: "trailing hole", dateGroups: [{grouping: "year", year: 2024}, ,]},
  {label: "empty", dateGroups: []}, {label: "not array", dateGroups: {}}, {label: "null list", dateGroups: null},
  {label: "null group", dateGroups: [null]}, {label: "array group", dateGroups: [[]]},
  {label: "unknown field", dateGroups: [{...complete, surprise: 1}]},
  {label: "bad grouping", dateGroups: [{...complete, grouping: "week"}]},
  {label: "missing grouping", dateGroups: [{year: 2024}]},
];
for (const [index, field] of fields.entries()) {
  const missing: Record<string, unknown> = {...complete}; delete missing[field];
  invalidGroups.push({label: `missing ${field}`, dateGroups: [missing]});
  const [minimum, maximum] = [[1900, 9999], [1, 12], [1, 31], [0, 23], [0, 59], [0, 59]][index];
  for (const value of [minimum - 1, maximum + 1, minimum + 0.5, "1", null])
    invalidGroups.push({label: `${field}=${JSON.stringify(value)}`, dateGroups: [{...complete, [field]: value}]});
  if (index > 0) invalidGroups.push({label: `${field} below grouping`, dateGroups: [{grouping: "year", year: 2024, [field]: minimum}]});
}

it.each(invalidGroups)("rejects $label on command and strict native decode without publication", async ({dateGroups}) => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 3}, () => {});
  try {
    const before = runtime.snapshot();
    const invalid = {type: "oneOf", values: [], dateGroups};
    expect(await runtime.execute({kind: "filter.set", target, range, criteria: {0: invalid}} as unknown as WorkbookCommand))
      .toMatchObject({status: "rejected", code: "invalidFilter"});
    expect(runtime.snapshot()).toBe(before);
    const document = JSON.parse(JSON.stringify(before.document()));
    document.sheets[sheetId].filters = {default: {range, hasHeaders: true, hasTotals: false, criteria: {0: invalid}, hiddenRows: {}}};
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    if (loaded.status === "loaded") loaded.runtime.dispose();
    expect(loaded).toMatchObject({status: "rejected"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it.each([
  {calculationLimits: {maxMaterializedCells: 2}, lastRow: 0},
  {calculationLimits: {maxDependencyEdges: 3}, lastRow: 1},
])("charges values plus groups against $calculationLimits", async ({calculationLimits, lastRow}) => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 3, calculationLimits}, () => {});
  try {
    const budgetRange = {start: {row: 0, col: 0}, end: {row: lastRow, col: 0}};
    await commit(runtime, {kind: "filter.set", target, range: budgetRange, criteria: {0: {type: "oneOf", values: ["text"]}}});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual(lastRow === 0 ? {} : {1: true});
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "filter.set", target, range: budgetRange, criteria: {0: {type: "oneOf", values: ["text"],
      dateGroups: [{grouping: "year", year: 2024}, {grouping: "year", year: 2025}]}}}))
      .toMatchObject({status: "rejected", code: "calculationLimit"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});


it.each([
  {label: "blank inclusion", input: "", values: [], includeBlank: true, hiddenRows: {}},
  {label: "blank exclusion", input: "", values: [], includeBlank: false, hiddenRows: {1: true}},
  {label: "exact numeric alternative", input: "45366", values: [45366], includeBlank: false, hiddenRows: {}},
  {label: "non-numeric value", input: "text", values: [], includeBlank: false, hiddenRows: {1: true}},
])("$label avoids effective-format work under the cell-read limit", async ({input, values, includeBlank, hiddenRows}) => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 2, formulaFunctionPacks: [aggregates],
    calculationLimits: {maxCellReads: 50}}, () => {});
  try {
    const blankRange = {start: {row: 0, col: 0}, end: {row: 1, col: 0}};
    if (input) await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input}]});
    await commit(runtime, {kind: "cells.write", sheetId, writes: Array.from({length: 80}, (_, row) => ({row, col: 1, input: "1"}))});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
      condition: {type: "formula", formula: "=SUM($B$1:$B$80)>0"}, format: {displayFormat: "m/d/yyyy"},
    }});
    await commit(runtime, {kind: "filter.set", target, range: blankRange,
      criteria: {0: {type: "oneOf", values, includeBlank, dateGroups: [{grouping: "year", year: 2024}]}}});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual(hiddenRows);
    expect(runtime.snapshot().document().sheets[sheetId].filters?.default.hiddenRows).toEqual(hiddenRows);
  } finally {runtime.dispose();}
});

it("date groups ignore conditional formats overriding opposite authored formats", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 2}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      {row: 1, col: 0, input: "45366"}, {row: 2, col: 0, input: "45367"},
    ]});
    await commit(runtime, {kind: "cells.format", sheetId, writes: [
      {row: 1, col: 0, format: {displayFormat: "General"}}, {row: 2, col: 0, format: {displayFormat: "m/d/yyyy"}},
    ]});
    for (const [row, displayFormat] of [[1, "m/d/yyyy"], [2, "General"]] as const)
      await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
        ranges: [{start: {row, col: 0}, end: {row, col: 0}}], condition: {type: "formula", formula: "=TRUE"}, format: {displayFormat},
      }});
    await commit(runtime, {kind: "filter.set", target, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {0: march}});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({1: true});
    expect(runtime.snapshot().document().sheets[sheetId].filters?.default.hiddenRows).toEqual({1: true});
  } finally {runtime.dispose();}
});


it("probe 3 uses groups only for date cells, including inherited column formats", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 2}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      {row: 1, col: 0, input: "45366"}, {row: 2, col: 0, input: "45366"},
      {row: 3, col: 0, input: "45366"}, {row: 4, col: 0, input: "45367"},
      {row: 5, col: 0, input: "45658"},
    ]});
    await commit(runtime, {kind: "cells.formatRanges", sheetId,
      ranges: [{start: {row: 0, col: 0}, end: {row: 1048575, col: 0}}], format: {displayFormat: "m/d/yy"}});
    await commit(runtime, {kind: "cells.format", sheetId, writes: [
      {row: 2, col: 0, format: {displayFormat: "General"}}, {row: 3, col: 0, format: {displayFormat: "0.00"}},
    ]});
    await commit(runtime, {kind: "filter.set", target, range: {start: {row: 0, col: 0}, end: {row: 5, col: 0}},
      criteria: {0: {type: "oneOf", values: [45366], dateGroups: [{grouping: "year", year: 2025}]}}});
    // Excel hides the 0.00 row: display-text matching remains a separate limitation.
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({1: true, 4: true});
    expect(runtime.snapshot().document().sheets[sheetId].filters?.default.hiddenRows).toEqual({1: true, 4: true});
    expect(runtime.snapshot().document().sheets[sheetId].cells.find(cell => cell.row === 1 && cell.col === 0)?.data.format).toBeUndefined();
    expect(runtime.snapshot().document().sheets[sheetId].columnFormats).toEqual([{start: 0, end: 0, format: {displayFormat: "m/d/yy"}}]);
  } finally {runtime.dispose();}
});


it("group filtering reads inherited authored formats only for numeric rows", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 1}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      {row: 1, col: 0, input: "45366"}, {row: 2, col: 0, input: "text"},
    ]});
    await commit(runtime, {kind: "cells.formatRanges", sheetId,
      ranges: [{start: {row: 0, col: 0}, end: {row: 1048575, col: 0}}], format: {displayFormat: "m/d/yyyy"}});
    const reads = vi.spyOn(authoredFormats, "readEffectiveAuthoredFormat");
    try {
      await commit(runtime, {kind: "filter.set", target, range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}},
        criteria: {0: {type: "oneOf", values: [45366, "text"], includeBlank: true, dateGroups: [{grouping: "year", year: 2025}]}}});
      // The authored-format read boundary is the laziness contract, including axis inheritance.
      expect(reads.mock.calls.map(([, row, col]) => ({row, col}))).toEqual([{row: 1, col: 0}]);
      expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({1: true});
      expect(runtime.snapshot().document().sheets[sheetId].filters?.default.hiddenRows).toEqual({1: true});
    } finally {reads.mockRestore();}
  } finally {runtime.dispose();}
});
