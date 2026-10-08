import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareStructuralWorkbookBase } from "../prepare-structural-workbook-base";
import { createCandidateFormatReader } from "../create-candidate-format-reader";
import { createFormulaEnvironment } from "../formula-environment";
import { ownData } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { AuthoredConditionalFormatRule } from "../model/workbook";
import { prepareStructuralConditionalFormats } from "../features/structural-conditional-formats";
import { AxisSplice } from "../internal/axis-splice";
const budget = () => createCalculationBudget(resolveCalculationLimits()), registry = createFormulaEnvironment([]);

it("projects retained scoped anchors beyond a smaller grid and rejects insertion overflow", () => {
  const host = {id: "s", name: "S"}, splice = new AxisSplice("insert", 10, 0, 2);
  const rule: AuthoredConditionalFormatRule = {id: "r", priority: 0, ranges: [], formulaAnchor: {row: 100, col: 1},
    scope: {kind: "pivotTableValues", pivotTableId: "p", measureId: "sum"},
    condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: {bold: true}};
  expect(prepareStructuralConditionalFormats([rule], host, host, "row", splice, budget())?.[0].formulaAnchor).toEqual({row: 102, col: 1});
  expect(() => prepareStructuralConditionalFormats([{...rule, formulaAnchor: {row: Number.MAX_SAFE_INTEGER - 1, col: 1}}],
    host, host, "row", splice, budget())).toThrow("coordinate");
});

it("carries one conditional-format rule through structural preparation into actual format evaluation", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 15, col: 1, input: "8"}, {row: 16, col: 1, input: "0"}]});
  const before = runtime.read(), state = before.state, source = state.document.sheets["sheet-1"];
  const rule: AuthoredConditionalFormatRule = {id: "r", priority: 7, stopIfTrue: true,
    ranges: [{start: {row: 0, col: 0}, end: {row: 14, col: 0}}], condition: {type: "formula", formula: "=B6>3"}, format: {bold: true}};
  const document = ownData({...state.document, sheets: {...state.document.sheets, [source.id]: {...source, conditionalFormats: [rule]}}});
  const prepared = prepareStructuralWorkbookBase(document, source.id, "row", "insert", 5, 1, budget());
  const rules = prepared.document.sheets[source.id].conditionalFormats!;
  expect(rules).toHaveLength(1); expect(rules[0]).toMatchObject({id: "r", priority: 7, stopIfTrue: true});
  expect(rules[0].ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 15, col: 0}}]);
  const candidate = ownData({...state, document: prepared.document});
  expect(createCandidateFormatReader(candidate, registry, new Date(0), budget()).read(source.id, {row: 11, col: 0})).toMatchObject({format: {bold: true}});
  expect(runtime.read()).toBe(before);
});

it("moves a deleted visual-threshold anchor to surviving coverage without splitting the population", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "5"}, {row: 3, col: 0, input: "10"}, {row: 7, col: 1, input: "0"}]});
  const state = runtime.read().state, source = state.document.sheets["sheet-1"];
  const rule: AuthoredConditionalFormatRule = {id: "r", priority: 0, formulaAnchor: {row: 1, col: 0},
    ranges: [{start: {row: 1, col: 0}, end: {row: 3, col: 0}}], condition: {type: "dataBar", color: "#0000ff",
      min: {type: "formula", value: {kind: "formula", formula: "=B7"}}}, format: {}};
  const document = ownData({...state.document, sheets: {...state.document.sheets, [source.id]: {...source, conditionalFormats: [rule]}}});
  const prepared = prepareStructuralWorkbookBase(document, source.id, "row", "delete", 1, 1, budget());
  const rules = prepared.document.sheets[source.id].conditionalFormats!;
  expect(rules).toHaveLength(1); expect(rules[0].formulaAnchor).toEqual({row: 1, col: 0});
  const candidate = ownData({...state, document: prepared.document});
  expect(createCandidateFormatReader(candidate, registry, new Date(0), budget()).read(source.id, {row: 1, col: 0}).format?.dataBar).toBeDefined();
  const deleted = prepareStructuralWorkbookBase(prepared.document, source.id, "row", "delete", 1, 2, budget());
  expect(deleted.document.sheets[source.id].conditionalFormats).toEqual([]);
});
