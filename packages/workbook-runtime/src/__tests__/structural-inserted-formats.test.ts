import {expect, it} from "vitest";
import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as permissions} from "@msheet/core/protection";
import type {CellFormat} from "@msheet/core/types";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type SingleWorkbookCommand} from "../index";
import {CellEditor, storedCells, readStoredCell} from "../internal/cell-store";
import {AxisSplice} from "../internal/axis-splice";
import type {AuthoredCell} from "../model/workbook";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {planStructuralInsertedFormats} from "../features/structural-inserted-formats";
import {strictReload} from "./helpers/strict-reload";

const sheetId = "sheet-1", yellow = "#ffff00", red = "#ff0000", blue = "#0000ff", green = "#008000";
const empty = {kind: "literal" as const, input: "", value: null};
const area = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const create = (rows = 40, cols = MAX_COLS) => createWorkbookRuntime({rows, cols, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
const sheet = (runtime: WorkbookRuntime) => runtime.snapshot().document().sheets[sheetId];
const fmt = (runtime: WorkbookRuntime, row: number, col: number) => runtime.snapshot().authoredFormat(sheetId, {row, col});
const record = (runtime: WorkbookRuntime, row: number, col: number) => sheet(runtime).cells.find(cell => cell.row === row && cell.col === col);
async function commit(runtime: WorkbookRuntime, command: SingleWorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error("Expected commit");
  return result.commit;
}
const format = (runtime: WorkbookRuntime, row: number, col: number, value: CellFormat) =>
  commit(runtime, {kind: "cells.format", sheetId, writes: [{row, col, format: value}]});
const rangeFormat = (runtime: WorkbookRuntime, range: ReturnType<typeof area>, value: CellFormat) =>
  commit(runtime, {kind: "cells.formatRanges", sheetId, ranges: [range], format: value});
const insert = (runtime: WorkbookRuntime, axis: "row" | "column", index: number, count = 1) =>
  commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis, operation: "insert", index, count});
async function i1(runtime: WorkbookRuntime) {
  await rangeFormat(runtime, area(0, 3, MAX_ROWS - 1, MAX_COLS - 1), {bgColor: yellow});
  await rangeFormat(runtime, area(2, 0, 2, MAX_COLS - 1), {bold: true});
  await format(runtime, 2, 0, {bgColor: red});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "b3"}]});
  await format(runtime, 2, 7, {italic: true});
}
function assertI1Row(runtime: WorkbookRuntime, row: number) {
  expect([0, 1, 2, 4, 7, 16383].map(col => fmt(runtime, row, col))).toEqual([
    {bold: true, bgColor: red}, {bold: true}, {bold: true}, {bold: true, bgColor: yellow},
    {bold: true, bgColor: yellow, italic: true}, {bold: true, bgColor: yellow},
  ]);
  expect(sheet(runtime).cells.filter(cell => cell.row === row)).toEqual([
    {row, col: 0, data: {content: empty, format: {bold: true, bgColor: red}}},
    {row, col: 1, data: {content: empty, format: {bold: true}}},
    {row, col: 2, data: {content: empty, format: {bold: true}}},
    {row, col: 7, data: {content: empty, format: {bold: true, bgColor: yellow, italic: true}}},
  ]);
  expect(runtime.snapshot().cell(sheetId, {row, col: 1})).toMatchObject({input: "", value: null});
}
it("I1 copies exception records verbatim with differential formats, strict reload and exact undo/redo", async () => {
  const runtime = create();
  try {
    await i1(runtime); const before = runtime.snapshot(), document = before.document();
    const history = await insert(runtime, "row", 3);
    assertI1Row(runtime, 3);
    expect(fmt(runtime, 4, 4)).toEqual({bgColor: yellow});
    const cols = [...new Set([...Array.from({length: 13}, (_, i) => i), 16383, ...document.sheets[sheetId].cells.map(cell => cell.col)])];
    expect(cols).toHaveLength(14);
    for (const col of cols) expect(fmt(runtime, 3, col)).toEqual(before.authoredFormat(sheetId, {row: 2, col}));
    const committed = runtime.snapshot().document();
    strictReload(runtime, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
    expect((await runtime.restore(history.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(document);
    expect((await runtime.restore(history.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(committed);
  } finally {runtime.dispose();}
});
it("I2 copies every inserted row from the original donor", async () => {
  const runtime = create();
  try {await i1(runtime); await insert(runtime, "row", 3, 2); assertI1Row(runtime, 3); assertI1Row(runtime, 4);
    expect(fmt(runtime, 5, 4)).toEqual({bgColor: yellow});
  } finally {runtime.dispose();}
});
it("I3 copies own formats without a row run and keeps record-less cells sparse", async () => {
  const runtime = create();
  try {
    await rangeFormat(runtime, area(0, 3, MAX_ROWS - 1, MAX_COLS - 1), {bgColor: yellow});
    await format(runtime, 9, 1, {italic: true}); await format(runtime, 9, 2, {bgColor: red});
    await insert(runtime, "row", 10);
    expect([0, 1, 2, 4].map(col => fmt(runtime, 10, col))).toEqual([undefined, {italic: true}, {bgColor: red}, {bgColor: yellow}]);
    expect(sheet(runtime).cells.filter(cell => cell.row === 10).map(cell => cell.col)).toEqual([1, 2]);
  } finally {runtime.dispose();}
});
it("I4 copies column records with differential formats and unchanged row coverage", async () => {
  const runtime = create(MAX_ROWS, 20);
  try {
    await rangeFormat(runtime, area(1, 0, 1, MAX_COLS - 1), {bgColor: blue});
    await rangeFormat(runtime, area(0, 2, MAX_ROWS - 1, 2), {italic: true});
    await format(runtime, 4, 2, {bgColor: red}); const before = runtime.snapshot();
    await insert(runtime, "column", 3);
    expect([1, 4, 8].map(row => fmt(runtime, row, 3))).toEqual([{bgColor: blue, italic: true}, {italic: true, bgColor: red}, {italic: true}]);
    expect(sheet(runtime).cells.filter(cell => cell.col === 3).map(cell => cell.row)).toEqual([1, 4]);
    expect(record(runtime, 8, 3)).toBeUndefined(); expect(fmt(runtime, 1, 4)).toEqual({bgColor: blue});
    expect(sheet(runtime).columnFormats).toEqual([{start: 2, end: 3, format: {italic: true}}]);
    const rows = [...Array.from({length: 13}, (_, i) => i), MAX_ROWS - 1]; expect(rows).toHaveLength(14);
    for (const row of rows) expect(fmt(runtime, row, 3)).toEqual(before.authoredFormat(sheetId, {row, col: 2}));
  } finally {runtime.dispose();}
});
it("I4 count two copies exact blank records into both columns and moves the following column by two", async () => {
  const runtime = create(MAX_ROWS, 20);
  try {
    await rangeFormat(runtime, area(1, 0, 1, MAX_COLS - 1), {bgColor: blue});
    await rangeFormat(runtime, area(0, 2, MAX_ROWS - 1, 2), {italic: true});
    await format(runtime, 4, 2, {bgColor: red});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 8, col: 3, input: "following"}]});
    await format(runtime, 8, 3, {bold: true});
    await insert(runtime, "column", 3, 2);
    for (const col of [3, 4]) {
      expect(sheet(runtime).cells.filter(cell => cell.col === col)).toEqual([
        {row: 1, col, data: {content: empty, format: {bgColor: blue, italic: true}}},
        {row: 4, col, data: {content: empty, format: {italic: true, bgColor: red}}},
      ]);
      expect([1, 4, 8].map(row => fmt(runtime, row, col))).toEqual([
        {bgColor: blue, italic: true}, {italic: true, bgColor: red}, {italic: true},
      ]);
      expect(record(runtime, 8, col)).toBeUndefined();
    }
    expect(sheet(runtime).cells).toHaveLength(7);
    expect(record(runtime, 8, 5)?.data).toEqual({
      content: {kind: "literal", input: "following", value: "following", source: {kind: "text"}}, format: {bold: true},
    });
    expect(runtime.snapshot().cell(sheetId, {row: 8, col: 5})?.value).toBe("following");
    expect(fmt(runtime, 8, 5)).toEqual({bold: true});
    expect(fmt(runtime, 1, 5)).toEqual({bgColor: blue});
    expect(sheet(runtime).columnFormats).toEqual([{start: 2, end: 4, format: {italic: true}}]);
  } finally {runtime.dispose();}
});
it.each(["row", "column"] as const)("p3 %s insertion at zero inherits no records or axis format", async axis => {
  const runtime = create();
  try {
    await rangeFormat(runtime, axis === "row" ? area(0, 0, 0, MAX_COLS - 1) : area(0, 0, MAX_ROWS - 1, 0), {italic: true});
    await format(runtime, 0, 0, {bold: true});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "old"}]});
    await insert(runtime, axis, 0);
    expect(sheet(runtime).cells.filter(cell => (axis === "row" ? cell.row : cell.col) === 0)).toEqual([]);
    expect(fmt(runtime, 0, 0)).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, axis === "row" ? {row: 1, col: 0} : {row: 0, col: 1})?.input).toBe("old");
  } finally {runtime.dispose();}
});
it("copies explicit default {} without restoring column fill", async () => {
  const runtime = create();
  try {
    await rangeFormat(runtime, area(0, 10, MAX_ROWS - 1, 10), {bgColor: green});
    await commit(runtime, {kind: "cells.clearFormatting", sheetId, ranges: [area(4, 10)]}); await insert(runtime, "row", 5);
    expect(record(runtime, 5, 10)).toEqual({row: 5, col: 10, data: {content: empty, format: {}}});
    expect(fmt(runtime, 5, 10)).toEqual({}); expect(fmt(runtime, 6, 10)).toEqual({bgColor: green});
  } finally {runtime.dispose();}
});
it("allowlists only format and exact empty literal, excluding formulas, notes, hyperlinks and value-only records", async () => {
  const seed = create(), doc = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  doc.sheets[sheetId].cells = [
    {row: 2, col: 0, data: {content: empty, format: {bold: true}}},
    {row: 2, col: 1, data: {content: empty, format: {italic: true}, note: {author: "A", text: "note"}, commentThread: {
      persons: [{id: "11111111-1111-4111-8111-111111111111", displayName: "Reviewer"}],
      comments: [{id: "22222222-2222-4222-8222-222222222222", personId: "11111111-1111-4111-8111-111111111111", createdAt: "2026-08-21T10:00:00.000Z", text: "comment"}],
    }, hyperlink: {kind: "external", target: "https://example.com"}}},
    {row: 2, col: 2, data: {content: {kind: "literal", input: "value", value: "value"}}},
  ];
  const loaded = loadWorkbookRuntime(doc, {resultAgreement: "recompute"}, error => {throw error;});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "=1+1"}]});
    await insert(runtime, "row", 3);
    expect(sheet(runtime).cells.filter(cell => cell.row === 3)).toEqual([
      {row: 3, col: 0, data: {content: empty, format: {bold: true}}},
      {row: 3, col: 1, data: {content: empty, format: {italic: true}}},
    ]);
  } finally {runtime.dispose();}
});
it("copies protection fields with insertRows permission alone", async () => {
  const runtime = create();
  try {
    await format(runtime, 2, 0, {locked: false, hiddenFormula: true});
    await commit(runtime, {kind: "sheet.protect", sheetId, definition: {permissions: {...permissions, insertRows: true}}});
    await insert(runtime, "row", 3);
    expect(fmt(runtime, 3, 0)).toEqual({locked: false, hiddenFormula: true}); expect(record(runtime, 3, 1)).toBeUndefined();
    expect(sheet(runtime).cells.filter(cell => cell.row === 3)).toHaveLength(1);
  } finally {runtime.dispose();}
});
it("precharges 10000 copies and rejects atomically where bare insertion fits", async () => {
  const seed = create(40, 60);
  for (let col = 0; col < 50; col++) await format(seed, 2, col, {bold: true});
  const doc = seed.snapshot().document(); seed.dispose();
  const loaded = loadWorkbookRuntime(doc, {calculationLimits: {maxMaterializedCells: 5000}}, error => {throw error;});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    const before = runtime.snapshot(); expect(sheet(runtime).cells).toHaveLength(50);
    expect(await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 3, count: 200}))
      .toMatchObject({status: "rejected", code: "calculationLimit", message: "Calculation limit exceeded: maxMaterializedCells"});
    expect(runtime.snapshot()).toBe(before);
    await insert(runtime, "row", 1, 200);
    expect(sheet(runtime).cells).toHaveLength(50); expect(fmt(runtime, 202, 0)).toEqual({bold: true});
  } finally {runtime.dispose();}
});
it("clips copied rows at MAX_ROWS with a safe blank tail", async () => {
  const runtime = create(MAX_ROWS, 2);
  try {
    await format(runtime, MAX_ROWS - 3, 0, {bold: true}); await insert(runtime, "row", MAX_ROWS - 2, 3);
    expect(sheet(runtime).gridRows).toBe(1048576);
    expect(sheet(runtime).cells).toEqual([1048573, 1048574, 1048575].map(row => ({row, col: 0, data: {content: empty, format: {bold: true}}})));
  } finally {runtime.dispose();}
});
it("retains copied formats under calculated-column formulas on table append", async () => {
  const runtime = create(10, 5);
  try {
    await commit(runtime, {kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 2}, name: "Sales"});
    const columnId = runtime.snapshot().document().tables["table-1"].columns[1].id;
    await commit(runtime, {kind: "table.setColumnFormula", tableId: "table-1", columnId, formula: "=A2*2", overridePolicy: "replace"});
    await format(runtime, 2, 1, {bold: true}); await format(runtime, 2, 2, {bold: true});
    await commit(runtime, {kind: "table.spliceRows", tableId: "table-1", operation: "insert", index: 2, count: 1});
    expect(record(runtime, 3, 1)?.data).toEqual({content: {kind: "formula", formula: "=A4*2"}, format: {bold: true}});
    expect(record(runtime, 3, 2)?.data).toEqual({content: empty, format: {bold: true}});
    expect(sheet(runtime).cells.filter(cell => cell.row === 3)).toHaveLength(2);
  } finally {runtime.dispose();}
});
it("copied empty literals do not obstruct SEQUENCE spills", async () => {
  const runtime = create(10, 3);
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=SEQUENCE(5)"}]});
    await format(runtime, 1, 0, {bold: true}); await insert(runtime, "row", 2);
    expect([0, 1, 2, 3, 4].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual([
      {kind: "number", value: 1}, {kind: "number", value: 2}, {kind: "number", value: 3}, {kind: "number", value: 4}, {kind: "number", value: 5},
    ]);
    expect(fmt(runtime, 2, 0)).toEqual({bold: true}); expect(record(runtime, 2, 0)?.data.content).toEqual(empty);
  } finally {runtime.dispose();}
});

it("table body index zero inherits header formats and inserted column headers retain left formats", async () => {
  const runtime = create(10, 5);
  try {
    await commit(runtime, {kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 2}, name: "Sales"});
    await format(runtime, 0, 0, {bold: true});
    await commit(runtime, {kind: "table.spliceRows", tableId: "table-1", operation: "insert", index: 0, count: 1});
    expect(record(runtime, 1, 0)?.data).toEqual({content: empty, format: {bold: true}});
    await commit(runtime, {kind: "table.spliceColumns", tableId: "table-1", operation: "insert", index: 1, count: 1});
    expect(record(runtime, 0, 1)?.data).toEqual({content: {kind: "literal", input: "Column22", value: "Column22", source: {kind: "text"}}, format: {bold: true}});
    expect(record(runtime, 1, 1)?.data).toEqual({content: empty, format: {bold: true}});
    expect(Object.keys(runtime.snapshot().document().tables)).toEqual(["table-1"]);
    expect(runtime.snapshot().document().tables["table-1"].columns).toHaveLength(4);
  } finally {runtime.dispose();}
});
it("copies records into merged non-anchor destinations without creating extra merges", async () => {
  const runtime = create(10, 5);
  try {
    await commit(runtime, {kind: "cells.merge", sheetId, range: area(1, 0, 3, 1), mode: "all", coveredContent: "discard"});
    await format(runtime, 2, 1, {italic: true});
    await insert(runtime, "row", 3);
    expect(record(runtime, 3, 1)?.data).toEqual({content: empty, format: {italic: true}});
    expect(Object.values(sheet(runtime).merges)).toEqual([{start: {row: 1, col: 0}, end: {row: 4, col: 1}}]);
    expect(sheet(runtime).cells.filter(cell => cell.row === 3)).toHaveLength(1);
  } finally {runtime.dispose();}
});

it("precharges 10000 copies in the owning planner before writing and preserves the sealed donor on rejection", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  for (let col = 0; col < 50; col++) editor.set(2, col, {content: empty, format: {bold: true}});
  const original = editor.finish().cells, splice = new AxisSplice("insert", 240, 3, 200);
  const limited = createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 5000}));
  const rejected = planStructuralInsertedFormats(original, original, "row", splice, 60, limited);
  expect(() => rejected.next()).toThrow("Calculation limit exceeded: maxMaterializedCells");
  expect([...storedCells(original)]).toHaveLength(50);
  expect(readStoredCell(original, 3, 0)).toEqual({present: false});
  const budget = createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 10000}));
  const plan = planStructuralInsertedFormats(original, original, "row", splice, 60, budget);
  let step = plan.next(); while (!step.done) step = plan.next();
  expect(step.value.changes).toHaveLength(10000);
  expect([...storedCells(step.value.cells)]).toHaveLength(10050);
  expect(budget.remaining("maxMaterializedCells")).toBe(0);
  expect(budget.remaining("maxCellReads")).toBe(4999950);
  expect(readStoredCell(step.value.cells, 202, 49)).toEqual({present: true, value: {content: empty, format: {bold: true}}});
  expect([...storedCells(original)]).toHaveLength(50);
});

it("charges reads for formatted and value-only donors before rejecting without changing source storage", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(2, 0, {content: empty, format: {bold: true}});
  editor.set(2, 1, {content: {kind: "literal", input: "5", value: {kind: "number", value: 5}}});
  const original = editor.finish().cells;
  const budget = createCalculationBudget(resolveCalculationLimits({maxCellReads: 1}));
  const plan = planStructuralInsertedFormats(original, original, "row", new AxisSplice("insert", 8, 3, 1), 2, budget);
  expect(() => plan.next()).toThrow("Calculation limit exceeded: maxCellReads");
  expect([...storedCells(original)]).toEqual([
    [2, 0, {content: empty, format: {bold: true}}],
    [2, 1, {content: {kind: "literal", input: "5", value: {kind: "number", value: 5}}}],
  ]);
  expect(readStoredCell(original, 3, 0)).toEqual({present: false});
  expect(readStoredCell(original, 3, 1)).toEqual({present: false});
});

it("yields twice for one donor copied into 128 rows, including the copy-loop checkpoint", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(2, 0, {content: empty, format: {bold: true}});
  const original = editor.finish().cells;
  const budget = createCalculationBudget(resolveCalculationLimits());
  const plan = planStructuralInsertedFormats(original, original, "row", new AxisSplice("insert", 140, 3, 128), 1, budget);
  let yields = 0, step = plan.next();
  while (!step.done) {yields++; step = plan.next();}
  expect(yields).toBe(2);
  expect(step.value.changes).toHaveLength(128);
  expect([...storedCells(step.value.cells)]).toHaveLength(129);
  expect(readStoredCell(step.value.cells, 3, 0)).toEqual({present: true, value: {content: empty, format: {bold: true}}});
  expect(readStoredCell(step.value.cells, 130, 0)).toEqual({present: true, value: {content: empty, format: {bold: true}}});
  expect([...storedCells(original)]).toEqual([[2, 0, {content: empty, format: {bold: true}}]]);
});

it("clearing a formatted value deletes its result and recalculates same-sheet and cross-sheet dependents with exact history", async () => {
  const runtime = create(8, 4);
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "5"}]});
    await format(runtime, 0, 0, {bold: true});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "=A1+1"}]});
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "=Sheet1!A1*2"}]});
    const before = runtime.snapshot().document();
    expect(before.results.cells).toEqual({
      [sheetId]: [{row: 0, col: 0, data: {value: {kind: "number", value: 5}}}, {row: 0, col: 1, data: {value: {kind: "number", value: 6}}}],
      "sheet-2": [{row: 0, col: 0, data: {value: {kind: "number", value: 10}}}],
    });
    const history = await commit(runtime, {kind: "cells.clearContent", sheetId, ranges: [area(0, 0)]});
    const after = runtime.snapshot().document();
    expect(after.results.cells).toEqual({
      [sheetId]: [{row: 0, col: 1, data: {value: {kind: "number", value: 1}}}],
      "sheet-2": [{row: 0, col: 0, data: {value: {kind: "number", value: 0}}}],
    });
    expect(after.sheets[sheetId].cells).toHaveLength(2);
    expect(record(runtime, 0, 0)?.data).toEqual({content: empty, format: {bold: true}});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toBeNull();
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 1});
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 0});
    strictReload(runtime, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
    expect((await runtime.restore(history.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(history.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it("clearing a formatted value in a literal-only workbook deletes its result before the first formula is written", async () => {
  const runtime = create(8, 4);
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "5"}]});
    await format(runtime, 0, 0, {bold: true});
    expect(runtime.snapshot().document().results.cells[sheetId]).toEqual([{row: 0, col: 0, data: {value: {kind: "number", value: 5}}}]);
    const before = runtime.snapshot().document();
    const history = await commit(runtime, {kind: "cells.clearContent", sheetId, ranges: [area(0, 0)]});
    const after = runtime.snapshot().document();
    expect(after.results.cells[sheetId]).toEqual([]);
    expect(after.sheets[sheetId].cells).toEqual([{row: 0, col: 0, data: {content: empty, format: {bold: true}}}]);
    strictReload(runtime, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
    expect((await runtime.restore(history.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(history.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "=A1+1"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 1});
    expect(runtime.snapshot().document().results.cells[sheetId]).toEqual([{row: 0, col: 1, data: {value: {kind: "number", value: 1}}}]);
  } finally {runtime.dispose();}
});
