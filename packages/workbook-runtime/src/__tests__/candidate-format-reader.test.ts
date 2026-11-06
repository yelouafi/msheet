import { prepareStructuralFormulaBindings } from "../features/structural-formula-bindings";
import { AxisSplice } from "../internal/axis-splice";
import type { AuthoredConditionalFormatRule } from "../model/workbook";
import { expect, it } from "vitest";
import type { ConditionalFormatRule } from "@msheet/core/types";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { createCandidateFormatReader } from "../create-candidate-format-reader";
import { createFormulaEnvironment } from "../formula-environment";
import { ownData } from "../internal/owned-data";
import { CellEditor } from "../internal/cell-store";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { AuthoredCell } from "../model/workbook";
import type { GeneratedCell } from "../model/generated-sheet";
import { prepareTableRangeReferences } from "../features/table-range-references";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";

const registry = createFormulaEnvironment([]);
const budget = () => createCalculationBudget(resolveCalculationLimits());
const rule = (condition: ConditionalFormatRule["condition"]): ConditionalFormatRule => ({id: "r", priority: 0,
  ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}], condition, format: {bgColor: "#0000ff", bold: false}});
function withRule(state: Parameters<typeof createCandidateFormatReader>[0], input: AuthoredConditionalFormatRule) {
  return ownData({...state, document: {...state.document, sheets: {...state.document.sheets,
    "sheet-1": {...state.document.sheets["sheet-1"], conditionalFormats: [input]}}}});
}

it("composes conditional patches last while keeping table visibility separate", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 0}});
  await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {bgColor: "#ff0000", bold: false}}]});
  const state = withRule(runtime.read().state, rule({type: "formula", formula: "=1=1"}));
  const result = createCandidateFormatReader(state, registry, budget()).read("sheet-1", {row: 0, col: 0});
  expect(result).toMatchObject({format: {bgColor: {hex: "#0000ff"}, bold: false}, hidden: false});
  expect(Object.isFrozen(result.format)).toBe(true);
  const hidden = ownData({...state, document: {...state.document, tables: {...state.document.tables,
    "table-1": {...state.document.tables["table-1"], style: {...state.document.tables["table-1"].style!, showHeaderRow: false}}}}});
  expect(createCandidateFormatReader(hidden, registry, budget()).read("sheet-1", {row: 0, col: 0})).toMatchObject({hidden: true, format: {bold: false}});
});

it("binds cross-sheet formulas to the captured candidate, not subsequent workbook commands", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "5"}]});
  const input = rule({type: "formula", formula: "=Other!A1>3"});
  const before = createCandidateFormatReader(withRule(runtime.read().state, input), registry, budget());
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "1"}]});
  const after = createCandidateFormatReader(withRule(runtime.read().state, input), registry, budget());
  expect(before.read("sheet-1", {row: 0, col: 0}).format).toMatchObject({bgColor: {hex: "#0000ff"}});
  expect(after.read("sheet-1", {row: 0, col: 0}).format).toEqual({textColor: {hex: "#000000"}});
});

it("keeps statistical rule caches private to the candidate", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "5"}, {row: 1, col: 0, input: "5"}]});
  const input = rule({type: "duplicateValues", operator: "duplicate"});
  const before = createCandidateFormatReader(withRule(runtime.read().state, input), registry, budget());
  expect(before.read("sheet-1", {row: 0, col: 0}).format).toMatchObject({bgColor: {hex: "#0000ff"}});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "9"}]});
  expect(createCandidateFormatReader(withRule(runtime.read().state, input), registry, budget()).read("sheet-1", {row: 0, col: 0}).format).toEqual({textColor: {hex: "#000000"}});
  expect(before.read("sheet-1", {row: 0, col: 0}).format).toMatchObject({bgColor: {hex: "#0000ff"}});
});

it("reads generated content through the same layer policy as Pivot capture and filters", () => {
  const initial = new WorkbookRuntime({}, () => {}).read().state;
  const authored = new CellEditor<AuthoredCell>(null), generated = new CellEditor<GeneratedCell>(null);
  authored.set(0, 0, {content: {kind: "formula", formula: "=99"}, format: {displayFormat: "0"}});
  generated.set(0, 0, {pivotId: "p", value: {kind: "number", value: 5}, displayFormat: "0.00"});
  const state = withRule(ownData({...initial, document: {...initial.document, sheets: {...initial.document.sheets,
    "sheet-1": {...initial.document.sheets["sheet-1"], cells: authored.finish().cells}}},
    calculation: {...initial.calculation, generated: {"sheet-1": {cells: generated.finish().cells, regions: []}}}}),
  rule({type: "cellValue", operator: "greaterThan", value: 3}));
  expect(createCandidateFormatReader(state, registry, budget()).read("sheet-1", {row: 0, col: 0}).format)
    .toMatchObject({bgColor: {hex: "#0000ff"}, displayFormat: "0.00"});
});

it("rejects missing targets and propagates shared read-budget failures through formula rules", () => {
  const initial = new WorkbookRuntime({}, () => {}).read().state;
  const state = withRule(initial, rule({type: "formula", formula: "=B1>3"}));
  const reader = createCandidateFormatReader(state, registry, createCalculationBudget(resolveCalculationLimits({maxCellReads: 2})));
  expect(() => reader.read("missing", {row: 0, col: 0})).toThrow("does not exist");
  expect(() => reader.read("sheet-1", {row: -1, col: 0})).toThrow("outside");
  expect(() => reader.read("sheet-1", {row: 0, col: 0})).toThrow("maxCellReads");
  expect(initial.document.sheets["sheet-1"].conditionalFormats).toBeUndefined();
});

it.each(["=[@Amount]>3", "=Sales[@Amount]>3"])("resolves %s in the rule cell context and preserves it after table removal", async formula => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"},
    {row: 1, col: 0, input: "5"}, {row: 2, col: 0, input: "2"}]});
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 0}});
  const input = {...rule({type: "formula", formula}), formulaAnchor: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 0}}]};
  const state = withRule(runtime.read().state, input), table = state.document.tables["table-1"];
  const reader = createCandidateFormatReader(state, registry, budget());
  expect(reader.read("sheet-1", {row: 1, col: 0}).format).toMatchObject({bgColor: {hex: "#0000ff"}});
  expect(reader.read("sheet-1", {row: 2, col: 0}).format?.bgColor).not.toEqual({hex: "#0000ff"});
  const rewritten = prepareTableRangeReferences(formula, table, "Sheet1", {sheetId: "sheet-1", cell: {row: 1, col: 0}, includeImplicit: true}, budget());
  const converted = withRule(ownData({...state, document: {...state.document, tables: {}}}), {...input, condition: {type: "formula", formula: rewritten}});
  const after = createCandidateFormatReader(converted, registry, budget());
  expect(after.read("sheet-1", {row: 1, col: 0}).format).toMatchObject({bgColor: {hex: "#0000ff"}});
  expect(after.read("sheet-1", {row: 2, col: 0}).format?.bgColor).not.toEqual({hex: "#0000ff"});
});

it("resolves sheet names without case sensitivity and propagates table lookup budget failure", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "8"}]});
  const state = withRule(runtime.read().state, rule({type: "formula", formula: "=oThEr!A1>3"}));
  expect(createCandidateFormatReader(state, registry, budget()).read("sheet-1", {row: 0, col: 0}).format).toMatchObject({bgColor: {hex: "#0000ff"}});
  const lookup = withRule(runtime.read().state, rule({type: "formula", formula: "=Missing[Amount]>3"}));
  const reader = createCandidateFormatReader(lookup, registry, createCalculationBudget(resolveCalculationLimits({maxDependencyEdges: 1})));
  expect(() => reader.read("sheet-1", {row: 0, col: 0})).toThrow("maxDependencyEdges");
});

it("reads whole table columns across sheets with distinct data and totals areas", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Source"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "Amount"},
    {row: 1, col: 0, input: "5"}, {row: 2, col: 0, input: "2"}]});
  await runtime.execute({kind: "table.create", sheetId: "sheet-2", name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 0}});
  expect(await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true})).toMatchObject({status: "committed"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 3, col: 0, input: "99"}]});
  const registry = createFormulaEnvironment([aggregates]);
  for (const formula of ["=SUM(sAlEs[Amount])=7", "=SUM(Sales[#Totals])=99", "=SUM(Sales[#All])=106"]) {
    const state = withRule(runtime.read().state, rule({type: "formula", formula}));
    expect(createCandidateFormatReader(state, registry, budget()).read("sheet-1", {row: 0, col: 0}).format).toMatchObject({bgColor: {hex: "#0000ff"}});
  }
});

it("preserves the target of a display name that collides with another sheet's internal ID", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  expect(await runtime.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "sheet-2"})).toMatchObject({status: "committed"});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "5"}]});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "9"}]});
  const state = withRule(runtime.read().state, rule({type: "formula", formula: "='SHEET-2'!A1=5"}));
  for (const sheetOrder of [["sheet-1", "sheet-2"], ["sheet-2", "sheet-1"]]) {
    const candidate = ownData({...state, document: {...state.document, sheetOrder}});
    expect(createCandidateFormatReader(candidate, registry, budget()).read("sheet-1", {row: 0, col: 0}).format).toMatchObject({bgColor: {hex: "#0000ff"}});
  }
});

it("rejects oversized formula ranges before their cells are read and keeps the reader failure terminal", async () => {
  // Blank rows past the used ones cost nothing, so the range holds 20 values.
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 20}, (_, row) => ({row, col: 0, input: "1"}))});
  const state = withRule(runtime.read().state, rule({type: "formula", formula: "=SUM(A1:A1000)>0"}));
  const limits = resolveCalculationLimits({maxArrayCells: 10}), shared = createCalculationBudget(limits);
  const reader = createCandidateFormatReader(state, createFormulaEnvironment([aggregates]), shared, limits);
  const readsBefore = shared.remaining("maxCellReads");
  expect(() => reader.read("sheet-1", {row: 0, col: 0})).toThrow("maxArrayCells");
  // The base cell, the rule target and the scan of 20 used rows' stored nodes, never the 1000-cell range.
  expect(readsBefore - shared.remaining("maxCellReads")).toBeLessThan(200);
  expect(() => reader.read("sheet-1", {row: 10, col: 0})).toThrow("maxArrayCells");
});

it("charges formula range allocation cumulatively across reads of the same candidate", () => {
  const initial = new WorkbookRuntime({}, () => {}).read().state;
  const state = withRule(initial, rule({type: "formula", formula: "=SUM(A1:A3)=0"}));
  const limits = resolveCalculationLimits({maxMaterializedCells: 8}), shared = createCalculationBudget(limits);
  const reader = createCandidateFormatReader(state, createFormulaEnvironment([aggregates]), shared, limits);
  expect(reader.read("sheet-1", {row: 0, col: 0}).format).toMatchObject({bgColor: {hex: "#0000ff"}});
  expect(() => reader.read("sheet-1", {row: 0, col: 0})).toThrow("maxMaterializedCells");
});

it.each([
  {type: "duplicateValues", operator: "duplicate"},
  {type: "rankedValues", direction: "top", mode: "count", value: 1},
  {type: "averageValues", operator: "aboveAverage"},
  {type: "colorScale", minColor: "#ff0000", maxColor: "#00ff00"},
  {type: "dataBar", color: "#4285f4"},
  {type: "iconSet", iconSet: "3Arrows", thresholds: [{type: "percent", value: 33}, {type: "percent", value: 67}]},
] satisfies ConditionalFormatRule["condition"][])("preflights combined statistical coverage for %j", async condition => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "5"}]});
  const input = {...rule(condition), ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}},
    {start: {row: 4, col: 0}, end: {row: 6, col: 0}}]};
  const limits = resolveCalculationLimits({maxArrayCells: 5}), shared = createCalculationBudget(limits);
  const reader = createCandidateFormatReader(withRule(runtime.read().state, input), registry, shared, limits);
  const before = shared.remaining("maxCellReads");
  expect(() => reader.read("sheet-1", {row: 0, col: 0})).toThrow("maxArrayCells");
  // Only preliminary target reads; the six-cell statistical scan never starts.
  expect(before - shared.remaining("maxCellReads")).toBeLessThanOrEqual(3);
  expect(() => reader.read("sheet-1", {row: 10, col: 0})).toThrow("maxArrayCells");
});

it("does not reserve a cached statistical working set again", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "5"}, {row: 1, col: 0, input: "5"}]});
  const state = withRule(runtime.read().state, rule({type: "duplicateValues", operator: "duplicate"}));
  const limits = resolveCalculationLimits({maxMaterializedCells: 8}), shared = createCalculationBudget(limits);
  const reader = createCandidateFormatReader(state, registry, shared, limits);
  expect(reader.read("sheet-1", {row: 0, col: 0}).format).toMatchObject({bgColor: {hex: "#0000ff"}});
  const remaining = shared.remaining("maxMaterializedCells");
  expect(reader.read("sheet-1", {row: 1, col: 0}).format).toMatchObject({bgColor: {hex: "#0000ff"}});
  expect(shared.remaining("maxMaterializedCells")).toBe(remaining);
});

it("charges a cached statistic again when each read is its own computation", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "5"}, {row: 1, col: 0, input: "5"}]});
  const state = withRule(runtime.read().state, rule({type: "duplicateValues", operator: "duplicate"}));
  const limits = resolveCalculationLimits({maxMaterializedCells: 40}), shared = createCalculationBudget(limits);
  const reader = createCandidateFormatReader(state, registry, shared, limits, true);
  const start = shared.remaining("maxMaterializedCells");
  expect(reader.read("sheet-1", {row: 0, col: 0}).format).toMatchObject({bgColor: {hex: "#0000ff"}});
  const first = start - shared.remaining("maxMaterializedCells"), middle = shared.remaining("maxMaterializedCells");
  expect(reader.read("sheet-1", {row: 1, col: 0}).format).toMatchObject({bgColor: {hex: "#0000ff"}});
  expect(first).toBeGreaterThan(0);
  expect(middle - shared.remaining("maxMaterializedCells")).toBe(first);
});

it.each([
  "=SUM(SEQUENCE(3,3))>0", "=SUM(RANDARRAY(3,3))>0", "=SUM({1,2;3,4})>0",
  "=SUM(EXPAND(B1:B1,3,3,0))>0", "=SUM(MAKEARRAY(3,3,LAMBDA(r,c,r+c)))>0",
  "=SUM(MUNIT(3))>0", "=SUM(HSTACK(1,2,3,4))>0", "=SUM(VSTACK(1,2,3,4))>0",
])("rejects function/literal array allocation in conditional formula %s", formula => {
  const initial = new WorkbookRuntime({}, () => {}).read().state;
  const limits = resolveCalculationLimits({maxArrayCells: 3}), shared = createCalculationBudget(limits);
  const reader = createCandidateFormatReader(withRule(initial, rule({type: "formula", formula})),
    createFormulaEnvironment(FORMULA_FUNCTION_PACKS), shared, limits);
  expect(() => reader.read("sheet-1", {row: 0, col: 0})).toThrow("maxArrayCells");
});

it("bounds conditional expression steps independently of cell-read counts", () => {
  const initial = new WorkbookRuntime({}, () => {}).read().state;
  const limits = resolveCalculationLimits({maxExpressionSteps: 2}), shared = createCalculationBudget(limits);
  const reader = createCandidateFormatReader(withRule(initial, rule({type: "formula", formula: "=1+2>0"})), registry, shared, limits);
  expect(() => reader.read("sheet-1", {row: 0, col: 0})).toThrow("maxExpressionSteps");
});

it.each(["B1:C1+1", "B1:C1>0", "ABS(B1:C1)", "IF(B1:C1,1,0)", "IFERROR(B1:C1,0)", "NOT(B1:C1)",
  "IMEXP(B1:C1)",
  "IMDIV(B1:C1,1)",
  "IMPOWER(B1:C1,2)",
  "SERIESSUM(B1:C1,1,1,1)",
  "FVSCHEDULE(B1:C1,0)",
  "VALUETOTEXT(B1:C1)",
  "TEXTBEFORE(B1:C1,\",\",1,0,0,\"\")",
  "REGEXEXTRACT(B1:C1,\".*\")",
  "REGEXREPLACE(B1:C1,\".*\",\"x\")",
  "REGEXTEST(B1:C1,\".*\")",
  "REGEXMATCH(B1:C1,\".*\")",
  "MAP(B1:C1,LAMBDA(x,x))",
  "SCAN(0,B1:C1,LAMBDA(a,x,a))",
  "BYROW(B1:C1,LAMBDA(x,1))",
  "BYCOL(B1:C1,LAMBDA(x,1))",
  "TAKE(B1:C1,1)",
  "DROP(B1:C1,,1)",
  "CHOOSECOLS(B1:C1,1)",
  "CHOOSEROWS(B1:C1,1)",
  "SORT(B1:C1)",
  "UNIQUE(B1:C1)",
  "TRANSPOSE(B1:C1)",
  "TOROW(B1:C1)",
  "TOCOL(B1:C1)",
  "WRAPROWS(B1:C1,1)",
  "WRAPCOLS(B1:C1,1)",
])(
  "preserves cumulative lifting failure in conditional formula %s", expression => {
    const initial = new WorkbookRuntime({}, () => {}).read().state;
    const limits = resolveCalculationLimits({maxMaterializedCells: 5});
    const makeReader = (formula: string) => createCandidateFormatReader(
      withRule(initial, rule({type: "formula", formula})), createFormulaEnvironment(FORMULA_FUNCTION_PACKS),
      createCalculationBudget(limits), limits,
    );
    const reader = makeReader(`=SUM(${expression})>0`);
    expect(() => reader.read("sheet-1", {row: 0, col: 0})).toThrow("maxMaterializedCells");
    expect(() => reader.read("sheet-1", {row: 0, col: 0})).toThrow("maxMaterializedCells");
    expect(() => makeReader("=SUM(B1:C1)>0").read("sheet-1", {row: 0, col: 0})).not.toThrow();
  },
);


it("uses rule-owned structural bindings in the actual candidate format reader", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 16, col: 1, input: "8"}, {row: 17, col: 1, input: "0"},
  ]});
  const state = runtime.read().state, source = state.document.sheets["sheet-1"], host = {id: source.id, name: source.name};
  const formula = "=B6>3";
  const bindings = prepareStructuralFormulaBindings({formula, anchor: {row: 0, col: 0}, host, target: host},
    [{start: {row: 0, col: 0}, end: {row: 14, col: 0}}], "row", new AxisSplice("insert", 29, 5, 1), budget());
  const bound: AuthoredConditionalFormatRule = {id: "bound", priority: 0,
    ranges: [{start: {row: 0, col: 0}, end: {row: 15, col: 0}}], formulaAnchor: {row: 0, col: 0},
    condition: {type: "formula", formula}, format: {bgColor: "#0000ff"}, formulaBindings: [{formula, bindings}]};
  const candidate = withRule(state, bound), reader = createCandidateFormatReader(candidate, registry, budget());
  expect(reader.read("sheet-1", {row: 11, col: 0})).toMatchObject({format: {bgColor: {hex: "#0000ff"}}});
  const missing = withRule(state, {...bound, formulaBindings: [{formula, bindings: []}]});
  expect(() => createCandidateFormatReader(missing, registry, budget()).read("sheet-1", {row: 11, col: 0})).toThrow("Missing");
  expect(state.document.sheets["sheet-1"].conditionalFormats).toBeUndefined();
});

it("lets generated displayFormat and indent override axis conflicts while retaining axis fill", () => {
  const initial = new WorkbookRuntime({}, () => {}).read().state;
  const generated = new CellEditor<GeneratedCell>(null);
  generated.set(0, 3, {pivotId: "p", value: {kind: "number", value: 5}, displayFormat: "0.00", indentLevel: 4});
  const state = ownData({...initial, document: {...initial.document, sheets: {...initial.document.sheets,
    "sheet-1": {...initial.document.sheets["sheet-1"], columnFormats: [{start: 3, end: 16383, format: {bgColor: "#ffffff", displayFormat: "0%", indent: 2}}]}}},
    calculation: {...initial.calculation, generated: {"sheet-1": {cells: generated.finish().cells, regions: []}}}});
  const reader = createCandidateFormatReader(state, registry, budget());
  expect(reader.read("sheet-1", {row: 0, col: 3}).format).toEqual({displayFormat: "0.00", indent: 4, bgColor: {hex: "#ffffff"}, textColor: {hex: "#000000"}});
  expect(reader.read("sheet-1", {row: 1, col: 3}).format).toEqual({displayFormat: "0%", indent: 2, bgColor: {hex: "#ffffff"}, textColor: {hex: "#000000"}});
});
