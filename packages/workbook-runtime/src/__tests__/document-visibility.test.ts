import { expect, it, vi } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { createFormulaEnvironment } from "../formula-environment";
import { reconstructDocumentVisibility } from "../reconstruct-document-visibility";
import { reconstructDocumentFormulas } from "../reconstruct-document-formulas";
import { decodeDocumentFilteredRows } from "../features/document-filtered-rows";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { ownData } from "../internal/owned-data";

const limits = resolveCalculationLimits(), budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const registry = createFormulaEnvironment(FORMULA_FUNCTION_PACKS);

it("strictly decodes complete exclusion maps and rejects ambiguous or foreign records", () => {
  const sheets = {s: {gridRows: 10}}, decode = (input: unknown) => decodeDocumentFilteredRows(input, sheets, budget());
  const input = {s: {2: true}}, captured = decode(input); input.s[2] = false;
  expect(captured).toEqual({s: {2: true}}); expect(Object.isFrozen(captured.s)).toBe(true);
  for (const value of [{}, {other: {}}, {s: {}, other: {}}, {s: {2: false}}, {s: {"02": true}}, {s: {10: true}}, {s: []}]) {
    expect(() => decode(value)).toThrow(TypeError);
  }
  const getter = vi.fn(() => ({})), accessors = {}; Object.defineProperty(accessors, "s", {get: getter});
  expect(() => decode(accessors)).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentFilteredRows({s: {2: true, 3: true}}, sheets, budget({maxCellReads: 1}))).toThrow("Calculation limit");
});

it("verifies reconstructed filtering and visibility-aware formulas against one saved state", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"},
    {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"}, {row: 4, col: 0, input: "=SUBTOTAL(109,A2:A3)"}]});
  expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"},
    range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, hasHeaders: true, criteria: {0: {type: "greaterThan", value: 5}}})).status).toBe("committed");
  const state = runtime.read().state;
  const decoded = decodeDocumentFilteredRows(JSON.parse(JSON.stringify(runtime.snapshot().document().results.filteredRows)), state.document.sheets, budget());
  const candidate = ownData({...state, calculation: {...state.calculation, filteredRows: decoded}});
  const replay = reconstructDocumentFormulas(candidate, registry, limits, budget());
  if (replay.status !== "prepared") throw new Error(`Unexpected ${replay.status}`);
  expect(reconstructDocumentVisibility(replay.state, registry, limits, budget())).toEqual({"sheet-1": {1: true}});
  const forged = ownData({...candidate, calculation: {...candidate.calculation, filteredRows: {"sheet-1": {}}}});
  expect(() => reconstructDocumentVisibility(forged, registry, limits, budget())).toThrow(TypeError);
  expect(() => reconstructDocumentFormulas(forged, registry, limits, budget())).toThrow(TypeError);
  expect(runtime.read().state).toBe(state);
});

it("uses conditional formatting when reconstructing color filters", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "3"}, {row: 1, col: 0, input: "9"}]});
  const range = {start: {row: 0, col: 0}, end: {row: 1, col: 0}};
  await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {ranges: [range],
    condition: {type: "formula", formula: "=A1>5"}, format: {bgColor: "#0000ff"}}});
  expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range,
    hasHeaders: false, criteria: {0: {type: "color", target: "bgColor", color: "#0000ff"}}})).status).toBe("committed");
  const state = runtime.read().state;
  expect(reconstructDocumentVisibility(state, registry, limits, budget())).toEqual({"sheet-1": {0: true}});
  expect(() => reconstructDocumentVisibility(state, registry, limits, budget({maxCellReads: 1}))).toThrow("Calculation limit");
  const sheet = state.document.sheets["sheet-1"];
  expect(() => reconstructDocumentVisibility(ownData({...state, document: {...state.document,
    sheets: {"sheet-1": {...sheet, conditionalFormats: []}}}}), registry, limits, budget())).toThrow(TypeError);
});
