import {afterEach, expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import type {WorkbookCommand} from "../commands";
import {readAuthoredFormat, readEffectiveAuthoredFormat} from "../features/authored-format-base";
import {readCandidateCell} from "../features/candidate-cell";
import {createCalculationBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";
import {createFormulaEnvironment} from "../formula-environment";
import {readFindCells} from "../read-find-cells";
import {readFindReplacements} from "../read-find-replacements";
import {readCellEditorInput} from "../read-cell-editor-input";
import {readCandidateEditorInput} from "../read-candidate-editor-input";

const sourceId = "sheet-1", sheetId = "sheet-2";
const runtimes: WorkbookRuntime[] = [];
afterEach(() => {for (const runtime of runtimes.splice(0)) runtime.dispose();});
async function fixture(options: {format?: string; amount?: string; axis?: "record" | "column" | "percent";
  year?: boolean; calculation?: boolean} = {}) {
  const runtime = new WorkbookRuntime({rows: 30, cols: 12}, error => {throw error;}); runtimes.push(runtime);
  expect((await runtime.execute({kind: "sheet.create", name: "Report"})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: sourceId, writes: [
    {row: 0, col: 0, input: "Date"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "45293"}, {row: 1, col: 1, input: options.amount ?? "0.123"},
    {row: 2, col: 0, input: "45300"}, {row: 2, col: 1, input: "0.456"},
  ]})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.format", sheetId: sourceId,
    writes: [1, 2].map(row => ({row, col: 0, format: {displayFormat: "m/d/yyyy"}}))})).status).toBe("committed");
  if (options.axis) {
    expect((await runtime.execute({kind: "cells.formatRanges", sheetId,
      ranges: [options.axis === "record" ? {start: {row: 20, col: 0}, end: {row: 20, col: 16383}}
        : {start: {row: 0, col: 1}, end: {row: 1048575, col: 1}}],
      format: options.axis === "record" ? {bold: true} : {displayFormat: options.axis === "percent" ? "0%" : "m/d/yyyy"}})).status).toBe("committed");
    if (options.axis === "record") expect((await runtime.execute({kind: "cells.format", sheetId,
      writes: [{row: 1, col: 1, format: {displayFormat: "m/d/yyyy"}}]})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId][options.axis === "record" ? "rowFormats" : "columnFormats"]).toHaveLength(1);
  }
  const definition: Extract<WorkbookCommand, {kind: "pivot.create"}>["definition"] = {rowFieldIds: ["date"], columnFieldIds: [], filters: [],
    measures: [{id: "amount", sourceFieldId: "amount", caption: "Amount", summarizeBy: "sum",
      ...(options.format ? {displayFormat: options.format} : {}),
      ...(options.calculation ? {valueCalculation: {kind: "percentOfGrandTotal"}} : {})}],
    ...(options.year ? {dateGroupings: [{fieldId: "date", levels: ["year"]}]} : {})};
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 0},
    source: {kind: "range", sheetId: sourceId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}},
      fieldIds: ["date", "amount"], refreshPolicy: "onSourceChange"}, definition})).status).toBe("committed");
  expect(runtime.snapshot().pivotReports()).toHaveLength(1);
  return runtime;
}

it("pivot editor uses generated date and percent formats, totals and regional settings", async () => {
  const runtime = await fixture({format: "0.00%"}), before = runtime.snapshot();
  expect(before.cells(sheetId, {start: {row: 0, col: 0}, end: {row: 3, col: 1}})).toHaveLength(8);
  expect(before.cell(sheetId, {row: 1, col: 0})).toMatchObject({value: {kind: "number", value: 45293}, format: {displayFormat: "m/d/yyyy"}});
  expect(before.cellEditorInput(sheetId, {row: 1, col: 0})).toBe("1/2/2024");
  expect(before.cellEditorInput(sheetId, {row: 1, col: 1})).toBe("12.3%");
  expect(before.cellEditorInput(sheetId, {row: 3, col: 1})).toBe("57.9%");
  expect((await runtime.execute({kind: "workbook.setSettings", settings: {dateOrderPreference: "dmy"}})).status).toBe("committed");
  expect(runtime.snapshot().cellEditorInput(sheetId, {row: 1, col: 0})).toBe("2/1/2024");
  expect((await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR"}})).status).toBe("committed");
  expect(runtime.snapshot().cellEditorInput(sheetId, {row: 1, col: 1})).toBe("12,3%");
  expect(before.cellEditorInput(sheetId, {row: 1, col: 0})).toBe("1/2/2024");
  expect(before.cell(sheetId, {row: 1, col: 1})?.input).toBe("");
});

it("Find Formulas matches pivot effective editor text only on the pivot sheet", async () => {
  const runtime = await fixture({format: "0.00%"}), snapshot = runtime.snapshot();
  const find = (query: string, lookIn: "formulas" | "values" = "formulas") => snapshot.findCells({sheetId, query, lookIn, matchEntireCell: true});
  expect(find("12.3%").map(({address, text}) => ({address, text}))).toEqual([{address: "B2", text: "12.3%"}]);
  expect(find("1/2/2024").map(({address, text}) => ({address, text}))).toEqual([{address: "A2", text: "1/2/2024"}]);
  expect(find("0.123")).toEqual([]);
  expect(find("45293")).toEqual([]);
  expect(find("12.30%", "values").map(match => match.address)).toEqual(["B2"]);
  expect(runtime.snapshot()).toBe(snapshot);
});

it("Find on an axis-formatted pivot keeps one cell-read charge per candidate", async () => {
  const runtime = await fixture({format: "0.00%", axis: "column"});
  const budget = createCalculationBudget({...DEFAULT_CALCULATION_LIMITS, maxCellReads: 8});
  expect(readFindCells(runtime.read().state, {sheetId, query: "12.3%", lookIn: "formulas", matchEntireCell: true},
    createFormulaEnvironment([]), budget).map(match => match.address)).toEqual(["B2"]);
});

it("candidate editor input without a supplied candidate spends only one cell read with axes", async () => {
  const runtime = await fixture({format: "0.00%", axis: "column"});
  const budget = createCalculationBudget({...DEFAULT_CALCULATION_LIMITS, maxCellReads: 1});
  expect(readCandidateEditorInput(runtime.read().state, sheetId, 1, 1, createFormulaEnvironment([]), budget)).toBe("12.3%");
  expect(budget.remaining("maxCellReads")).toBe(0);
  expect(budget.remaining("maxDependencyEdges")).toBe(1_000_000);
  expect(budget.remaining("maxFormulaEvaluations")).toBe(1_000_000);
  expect(budget.remaining("maxMaterializedCells")).toBe(10_000_000);
});

it("readFindReplacements skips generated pivot dates and percentages but keeps ordinary matches", async () => {
  // The date label has no authored record; the measure overlays an authored date format.
  const runtime = await fixture({format: "0.00%", axis: "record"});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 10, col: 4, input: "45293"}, {row: 10, col: 5, input: "0.123"},
  ]})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.format", sheetId, writes: [
    {row: 10, col: 4, format: {displayFormat: "m/d/yyyy"}}, {row: 10, col: 5, format: {displayFormat: "0.00%"}},
  ]})).status).toBe("committed");
  const before = runtime.snapshot(), state = runtime.read().state, registry = createFormulaEnvironment([]);
  const replacements = (query: string, replacement: string, coord?: {row: number; col: number}) => readFindReplacements(state,
    {sheetId, query, replacement, matchEntireCell: true, ...(coord ? {range: {start: coord, end: coord}, replaceAllOccurrences: false} : {})},
    registry, createCalculationBudget(DEFAULT_CALCULATION_LIMITS));
  expect(replacements("1/2/2024", "1/2/2025").map(({match, input, count}) => ({address: match.address, input, count})))
    .toEqual([{address: "E11", input: "1/2/2025", count: 1}]);
  expect(replacements("12.3%", "25%").map(({match, input, count}) => ({address: match.address, input, count})))
    .toEqual([{address: "F11", input: "25%", count: 1}]);
  expect(replacements("1/2/2024", "1/2/2025", {row: 1, col: 0})).toEqual([]);
  expect(replacements("12.3%", "25%", {row: 1, col: 1})).toEqual([]);
  for (const lookIn of ["formulas", "values"] as const) {
    expect(before.findCells({sheetId, query: "1/2/2024", lookIn, matchEntireCell: true}).map(match => match.address)).toEqual(["A2", "E11"]);
    expect(before.findCells({sheetId, query: lookIn === "formulas" ? "12.3%" : "12.30%", lookIn, matchEntireCell: true})
      .map(match => match.address)).toEqual(["B2", "F11"]);
  }
  expect(runtime.snapshot()).toBe(before);
});

it.each(["record", "column"] as const)("pivot generated format wins over authored %s with axes", async axis => {
  const runtime = await fixture({format: "0.00%", axis}), snapshot = runtime.snapshot();
  expect(snapshot.cellEditorInput(sheetId, {row: 1, col: 1})).toBe("12.3%");
  expect(snapshot.findCells({sheetId, query: "12.3%", lookIn: "formulas", matchEntireCell: true}).map(match => match.address)).toEqual(["B2"]);
  const before = runtime.read().state;
  expect(await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 1, input: "12.3%"})).toMatchObject({status: "rejected", code: "pivotResultCell"});
  expect(runtime.read().state).toBe(before);
});

it("regression: grouped numeric measures keep canonical editor precision in both locales", async () => {
  const runtime = await fixture({format: "#,##0.00", amount: "1234.5"});
  expect(runtime.snapshot().cellEditorInput(sheetId, {row: 1, col: 1})).toBe("1234.5");
  expect((await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR"}})).status).toBe("committed");
  expect(runtime.snapshot().cellEditorInput(sheetId, {row: 1, col: 1})).toBe("1234,5");
});

it("regression: a measure without pivot format inherits the column percent format", async () => {
  const runtime = await fixture({axis: "percent"});
  expect(runtime.snapshot().cellEditorInput(sheetId, {row: 1, col: 1})).toBe("12.3%");
});

it("year grouping edits and finds its string label as plain text", async () => {
  const runtime = await fixture({year: true});
  expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.value).toBe("2024");
  expect(runtime.snapshot().cellEditorInput(sheetId, {row: 1, col: 0})).toBe("2024");
  expect(runtime.snapshot().findCells({sheetId, query: "2024", lookIn: "formulas", matchEntireCell: true}).map(m => m.address)).toEqual(["A2"]);
  expect(runtime.snapshot().findCells({sheetId, query: "'2024", lookIn: "formulas", matchEntireCell: true})).toEqual([]);
  const before = runtime.read().state;
  expect(await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 0, input: "2024"})).toMatchObject({status: "rejected", code: "pivotResultCell"});
  expect(runtime.read().state).toBe(before);
});

it("generated year editor input rejects three expression steps and succeeds at exactly four", async () => {
  const runtime = await fixture({year: true}), before = runtime.snapshot();
  expect(before.cell(sheetId, {row: 1, col: 0})).toMatchObject({input: "", value: "2024"});
  const state = runtime.read().state, registry = createFormulaEnvironment([]);
  // The candidate read spends one cell read, no expression steps; empty
  // authored input costs zero, then the generated four-character value costs four.
  const below = createCalculationBudget({...DEFAULT_CALCULATION_LIMITS, maxExpressionSteps: 3});
  expect(() => readCandidateEditorInput(state, sheetId, 1, 0, registry, below))
    .toThrow("Calculation limit exceeded: maxExpressionSteps");
  const exact = createCalculationBudget({...DEFAULT_CALCULATION_LIMITS, maxExpressionSteps: 4});
  expect(readCandidateEditorInput(state, sheetId, 1, 0, registry, exact)).toBe("2024");
  expect(exact.remaining("maxExpressionSteps")).toBe(0);
  expect(exact.remaining("maxCellReads")).toBe(4_999_999);
  expect(runtime.snapshot()).toBe(before);
});

it("percent of grand total uses its default pivot percent format", async () => {
  const runtime = await fixture({calculation: true});
  expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.format?.displayFormat).toBe("0.00%");
  expect(runtime.snapshot().cellEditorInput(sheetId, {row: 1, col: 1})).toBe("21.2435233160622%");
});

it("ordinary literals keep authored editor text and effective format equality with axes", async () => {
  const runtime = await fixture();
  expect((await runtime.execute({kind: "cells.formatRanges", sheetId,
    ranges: [{start: {row: 0, col: 5}, end: {row: 1048575, col: 5}}], format: {displayFormat: "0%"}})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 10, col: 4, input: "45293"}, {row: 11, col: 5, input: "0.123"},
  ]})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 10, col: 4, format: {displayFormat: "m/d/yyyy"}}]})).status).toBe("committed");
  const state = runtime.read().state, sheet = state.document.sheets[sheetId];
  for (const coord of [{row: 10, col: 4}, {row: 11, col: 5}]) {
    const cell = readCandidateCell({cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
      generated: state.calculation.generated[sheetId]}, coord.row, coord.col, createCalculationBudget(DEFAULT_CALCULATION_LIMITS));
    expect(readEffectiveAuthoredFormat(sheet, coord.row, coord.col, cell)).toEqual(readAuthoredFormat(sheet, coord.row, coord.col));
  }
  const before = runtime.snapshot();
  expect(before.cellEditorInput(sheetId, {row: 10, col: 4})).toBe("1/2/2024");
  expect(before.cellEditorInput(sheetId, {row: 11, col: 5})).toBe("12.3%");
  expect(before.document().sheets[sheetId].cells.find(cell => cell.row === 11 && cell.col === 5)?.data.format).toBeUndefined();
  expect((await runtime.execute({kind: "cells.edit", sheetId, row: 11, col: 5, input: "12.3%"})).status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 11, col: 5})?.value).toEqual({kind: "number", value: 0.123});
  expect(runtime.snapshot().document().sheets[sheetId].cells.find(cell => cell.row === 11 && cell.col === 5)?.data.format).toBeUndefined();
});

it.each(["007", "TRUE", "=x", "1/2/2024"])("generated text %s stays plain even with source metadata", async text => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 12}, error => {throw error;}); runtimes.push(runtime);
  expect((await runtime.execute({kind: "cells.write", sheetId: sourceId, writes: [
    {row: 0, col: 0, input: "Label"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: `'${text}`}, {row: 1, col: 1, input: "10"},
  ]})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Text", sheetId: sourceId, anchor: {row: 8, col: 4},
    source: {kind: "range", sheetId: sourceId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["label", "amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["label"], columnFieldIds: [], filters: [], measures: [{id: "amount", sourceFieldId: "amount", caption: "Amount", summarizeBy: "sum"}]}})).status).toBe("committed");
  const snapshot = runtime.snapshot(), coord = {row: 9, col: 4};
  expect(snapshot.cell(sourceId, coord)?.value).toBe(text);
  expect(readCandidateEditorInput(runtime.read().state, sourceId, coord.row, coord.col, createFormulaEnvironment([]),
    createCalculationBudget(DEFAULT_CALCULATION_LIMITS), {input: "", value: text, source: {kind: "text"}})).toBe(text);
  expect(snapshot.cellEditorInput(sourceId, coord)).toBe(text);
  expect(snapshot.findCells({sheetId: sourceId, query: text, lookIn: "formulas", matchEntireCell: true}).map(m => m.address)).toEqual(["E10"]);
});

it("non-generated sourceless captured text still escapes numeric-looking input", async () => {
  const runtime = await fixture();
  const budget = createCalculationBudget(DEFAULT_CALCULATION_LIMITS);
  expect(readCellEditorInput({input: "", value: "2024"}, runtime.snapshot().settings, createFormulaEnvironment([]), budget)).toBe("'2024");
});

it.each(["rows", "columns"] as const)("replaceable Find filters generated ownership in %s order and retains scope", async searchBy => {
  const runtime = await fixture({year: true});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 10, col: 4, input: "x2024"}, {row: 14, col: 2, input: "y2024"},
  ]})).status).toBe("committed");
  const before = runtime.snapshot(), options = {sheetId, query: "2024", lookIn: "formulas" as const, searchBy};
  expect(before.findCells(options).map(m => m.address)).toEqual(searchBy === "rows" ? ["A2", "E11", "C15"] : ["A2", "C15", "E11"]);
  expect(before.findCells({...options, replaceableOnly: true}).map(m => m.address)).toEqual(searchBy === "rows" ? ["E11", "C15"] : ["C15", "E11"]);
  expect(before.findCells({...options, replaceableOnly: true, range: {start: {row: 0, col: 0}, end: {row: 11, col: 5}}}).map(m => m.address)).toEqual(["E11"]);
  expect(before.findCells({...options, replaceableOnly: true, within: "workbook"}).map(m => m.label)).toEqual(searchBy === "rows"
    ? ["Sheet1!A2", "Sheet1!A3", "Report!E11", "Report!C15"] : ["Sheet1!A2", "Sheet1!A3", "Report!C15", "Report!E11"]);
  expect(() => before.findCells({...options, replaceableOnly: "yes" as never})).toThrow("Invalid find options.");
  expect(before.isGeneratedOwnedFindMatch({sheetId, row: 1, col: 0})).toBe(true);
  expect(before.isGeneratedOwnedFindMatch({sheetId, row: 10, col: 4})).toBe(false);
  expect(runtime.snapshot()).toBe(before);
});
