import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {numberBackend} from "@msheet/core/numeric";
import { expect, it } from "vitest";
import { getConditionalFormatPatch } from "@msheet/conditional-formatting";
import type { ConditionalFormatCondition, Worksheet } from "@msheet/core/types";
import { createPivotRuleFormulaReader } from "../features/pivot-rule-formula-reader";
import { createPivotFormulaProgram, movePivotFormulaReferences, extendPivotFormulaProgram } from "../features/pivot-formula-program";
import { AxisSplice } from "../internal/axis-splice";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
function fixture() {
  const scope = {kind: "pivotTableValues" as const, pivotTableId: "report", measureId: "sum"};
  const formula = "=Data!B2";
  const program = extendPivotFormulaProgram(createPivotFormulaProgram({formula,
    formulaAnchor: {row: 1, col: 1}, reportAnchor: {row: 0, col: 0}, host: {id: "s", name: "Report"}}, budget()),
    {id: "data", name: "Data"}, "row", new AxisSplice("insert", 20, 0, 2), budget());
  return {scope, condition: {type: "formula" as const, formula}, formulas: {scope, slots: [{formula, program}]},
    report: {id: "report", sheetId: "s", sheetName: "Report", anchor: {row: 0, col: 0}, measureIds: ["sum", "count"],
      cells: [{offset: {row: 1, col: 1}, coordinates: {measureId: "sum"}},
        {offset: {row: 2, col: 1}, coordinates: {measureId: "count"}},
        {offset: {row: 3, col: 1}, coordinates: {measureId: "sum"}}]}, grid: {rows: 20, cols: 20}};
}
it("resolves retained history only for cells belonging to the current measure", () => {
  const reader = createPivotRuleFormulaReader(fixture(), budget());
  expect(reader.resolve("=Data!B2", {row: 1, col: 1})).toBe("=Data!B4");
  expect(reader.resolve("=Data!B2", {row: 3, col: 1})).toBe("=Data!B6");
  expect(() => reader.resolve("=Data!B2", {row: 2, col: 1})).toThrow("current measure");
  expect(() => reader.resolve("=stale", {row: 1, col: 1})).toThrow("slot");
});
it("owns membership and placement while refreshed snapshots acquire different callers", () => {
  const input = fixture(), old = createPivotRuleFormulaReader(input, budget());
  input.report.cells[0].coordinates.measureId = "count";
  input.report.cells[1].coordinates.measureId = "sum";
  const refreshed = createPivotRuleFormulaReader(input, budget());
  input.report.anchor.row = 10;
  expect(old.resolve("=Data!B2", {row: 1, col: 1})).toBe("=Data!B4");
  expect(() => refreshed.resolve("=Data!B2", {row: 1, col: 1})).toThrow("current measure");
  expect(refreshed.resolve("=Data!B2", {row: 2, col: 1})).toBe("=Data!B5");
});
it("retains complete programs across removed or empty measures and later reappearance", () => {
  const input = fixture();
  input.report.measureIds = ["count"];
  const removed = createPivotRuleFormulaReader(input, budget());
  expect(() => removed.resolve("=Data!B2", {row: 1, col: 1})).toThrow("current measure");
  input.report.measureIds.push("sum");
  const restored = createPivotRuleFormulaReader(input, budget());
  expect(restored.resolve("=Data!B2", {row: 1, col: 1})).toBe("=Data!B4");
  input.report.cells = [];
  const empty = createPivotRuleFormulaReader(input, budget());
  expect(() => empty.resolve("=Data!B2", {row: 1, col: 1})).toThrow("current measure");
  input.formulas.slots = [];
  expect(() => createPivotRuleFormulaReader(input, budget())).toThrow("Missing");
});
it("rejects foreign report ownership and invalid callers", () => {
  const input = fixture(); input.report.id = "other";
  expect(() => createPivotRuleFormulaReader(input, budget())).toThrow("scope");
  const reader = createPivotRuleFormulaReader(fixture(), budget());
  for (const row of [-1, NaN, 0.5, Number.MAX_SAFE_INTEGER])
    expect(() => reader.resolve("=Data!B2", {row, col: 1})).toThrow("caller");
});

it("separates threshold anchors from generated membership and rejects the wrong evaluation path", () => {
  const input = fixture(); input.report.cells = [];
  const reader = createPivotRuleFormulaReader({...input, condition: {type: "dataBar", color: "#4285f4",
    min: {type: "formula", value: {kind: "formula", formula: "=Data!B2"}}}}, budget());
  expect(reader.resolveThreshold("=Data!B2")).toEqual({cell: {row: 1, col: 1}, formula: "=Data!B4"});
  expect(() => reader.resolve("=Data!B2", {row: 1, col: 1})).toThrow("rule-wide");
  expect(() => reader.resolveThreshold("=stale")).toThrow("slot");
  expect(() => createPivotRuleFormulaReader(fixture(), budget()).resolveThreshold("=Data!B2")).toThrow("thresholds");
});

it("feeds historical threshold formulas and coordinates directly into conditional evaluation", () => {
  const input = fixture();
  const condition: ConditionalFormatCondition = {type: "dataBar", color: "#4285f4",
    min: {type: "formula", value: {kind: "formula", formula: "=Data!B2"}}};
  const reader = createPivotRuleFormulaReader({...input, condition}, budget());
  const source: Worksheet = {id: "s", name: "Report", cells: {}, borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {},
    conditionalFormats: [{id: "rule", priority: 0, condition, format: {}, formulaAnchor: {row: 0, col: 0},
      ranges: [{start: {row: 1, col: 1}, end: {row: 3, col: 1}}]}]};
  const data: Worksheet = {...source, id: "data", name: "Data", conditionalFormats: []};
  const reads: unknown[] = [];
  const options = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), sheets: {s: source, data}, getCellData: (sheetId: string, row: number, col: number) => {
    if (sheetId === "data") reads.push({row, col});
    const value = sheetId === "data" ? 0 : row * 5;
    return {input: String(value), value: {kind: "number" as const, value}};
  }};
  const patch = getConditionalFormatPatch(source, {row: 2, col: 1}, {...options, resolveFormula: owner => {
    expect(owner.evaluation).toBe("ruleThreshold"); return reader.resolveThreshold(owner.formula);
  }});
  expect(patch?.dataBar).toBeDefined();
  expect(reads).toEqual([{row: 3, col: 1}]);
  expect(patch).toEqual(getConditionalFormatPatch(source, {row: 2, col: 1}, {...options, resolveFormula: () => "=0"}));
});


it("preflights each current measure instance and rejects newly exposed partial moved references", () => {
  const input = fixture(), formula = "=SUM(Data!A1:A2)";
  const program = movePivotFormulaReferences(createPivotFormulaProgram({formula,
    formulaAnchor: {row: 0, col: 0}, reportAnchor: {row: 0, col: 0}, host: {id: "s", name: "Report"}}, budget()),
    {kind: "move", relocate: false, sourceRange: {start: {row: 0, col: 0}, end: {row: 1, col: 0}},
      targetStart: {row: 5, col: 2}, nameScope: {sourceSheetId: "data", sourceSheetName: "Data", targetSheetId: "out", targetSheetName: "Out",
        sourceLocalNames: [], unresolvedSourceNames: [], shadowedWorkbookNames: [], workbookQualifier: null}}, budget());
  input.condition.formula = formula;
  input.formulas.slots = [{formula, program}];
  input.report.cells = [{offset: {row: 0, col: 0}, coordinates: {measureId: "sum"}},
    {offset: {row: 1, col: 0}, coordinates: {measureId: "count"}}];
  const before = JSON.stringify(input);
  expect(createPivotRuleFormulaReader(input, budget()).preflight()).toEqual({checkedInstances: 1});
  expect(JSON.stringify(input)).toBe(before);
  input.report.cells[1].coordinates.measureId = "sum";
  expect(() => createPivotRuleFormulaReader(input, budget()).preflight()).toThrow();
  input.report.measureIds = ["count"];
  expect(createPivotRuleFormulaReader(input, budget()).preflight()).toEqual({checkedInstances: 0});
});
it("preflights thresholds independently of empty membership and enforces the shared budget", () => {
  const input = fixture(); input.report.cells = [];
  const reader = createPivotRuleFormulaReader({...input, condition: {type: "dataBar", color: "#4285f4",
    min: {type: "formula", value: {kind: "formula", formula: "=Data!B2"}}}}, budget());
  expect(reader.preflight()).toEqual({checkedInstances: 1});
  const limited = createCalculationBudget(resolveCalculationLimits({maxCellReads: 3}));
  const generated = createPivotRuleFormulaReader(fixture(), limited);
  expect(() => generated.preflight()).toThrow("maxCellReads");
});
