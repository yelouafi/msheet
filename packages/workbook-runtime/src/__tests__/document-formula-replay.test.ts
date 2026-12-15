import {logicalStorageData} from "./helpers/logical-storage-data";
import { expect, it, vi } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { createFormulaEnvironment } from "../formula-environment";
import { prepareDocumentFormulaCalculation } from "../prepare-document-formula-calculation";
import { decodeDocumentFormulaEvaluations } from "../features/document-formula-evaluations";
import { createCommandBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { ownData } from "../internal/owned-data";
import { CellEditor, readStoredCell } from "../internal/cell-store";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";

const limits = resolveCalculationLimits(), budget = () => createCommandBudget(limits);

it("rebuilds formula programs, dependencies and volatile results with retained inputs", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "=RAND()"}, {row: 1, col: 0, input: "=NOW()"},
    {row: 2, col: 0, input: "=RANDARRAY(1,2)"}, {row: 3, col: 0, input: "=A1+A2"},
    {row: 4, col: 0, input: "=1/0"}, {row: 5, col: 0, input: "=RAND("}, {row: 6, col: 0, input: "=A7"},
  ]})).status).toBe("committed");
  const calculated = runtime.read().state;
  await runtime.execute({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false});
  const state = runtime.read().state, document = runtime.snapshot().document();
  const sheet = state.document.sheets["sheet-1"];
  const retained = decodeDocumentFormulaEvaluations(JSON.parse(JSON.stringify(document.results.formulaEvaluations["sheet-1"])),
    sheet.cells, {rows: sheet.gridRows, cols: sheet.gridCols}, budget());
  const candidate = ownData({...state, calculation: {...state.calculation, programs: {}, dependencies: {}, readIndex: {},
    volatileFormulas: {}, spillAnchors: {}, formulaEvaluations: {"sheet-1": retained}}});
  const registry = createFormulaEnvironment(FORMULA_FUNCTION_PACKS);
  const entropy = vi.spyOn(Math, "random").mockImplementation(() => {throw new Error("Replay must not consume host entropy.");});
  try {
    const prepared = prepareDocumentFormulaCalculation(candidate, registry, limits, budget(), candidate.calculation.formulaEvaluations);
    if (prepared.status !== "prepared") throw new Error(`Unexpected ${prepared.status}`);
    expect(logicalStorageData(prepared.state.calculation.cells)).toEqual(logicalStorageData(calculated.calculation.cells));
    expect(logicalStorageData(prepared.state.calculation.dependencies)).toEqual(logicalStorageData(calculated.calculation.dependencies));
    expect(logicalStorageData(prepared.state.calculation.formulaEvaluations)).toEqual(logicalStorageData(calculated.calculation.formulaEvaluations));
    expect(readStoredCell(prepared.state.calculation.programs["sheet-1"], 3, 0).present).toBe(true);
    expect(prepared.state.calculation.readIndex).not.toEqual({});
    expect(entropy).not.toHaveBeenCalled();
    expect(() => prepareDocumentFormulaCalculation(ownData({...candidate, calculation: {...candidate.calculation, formulaEvaluations: {}}}),
      registry, limits, budget(), {})).toThrow("Missing retained");
  } finally {entropy.mockRestore();}
});

it("requires exact formula ownership and owns decoded evaluation records", () => {
  const authored = new CellEditor<AuthoredCell>(null);
  authored.set(0, 0, {content: {kind: "formula", formula: "=BROKEN("}});
  authored.set(1, 0, {content: {kind: "literal", input: "1", value: {kind: "number", value: 1}}});
  const cells = authored.finish().cells, grid = {rows: 10, cols: 10};
  const input = [{row: 0, col: 0, data: {timeZoneOffsetMinutes: 0, time: 100, randomSeed: 2}}];
  const decode = (value: unknown) => decodeDocumentFormulaEvaluations(value, cells, grid, budget());
  const owned = decode(input); input[0].data.time = 200;
  expect(readStoredCell(owned, 0, 0)).toMatchObject({value: {time: 100}});
  for (const invalid of [[], [...input, input[0]], [...input, {row: 1, col: 0, data: input[0].data}],
    [...input, {row: 2, col: 0, data: input[0].data}], [{...input[0], data: {timeZoneOffsetMinutes: 0, time: 1.5, randomSeed: 2}}]]) {
    expect(() => decode(invalid)).toThrow(TypeError);
  }
  const getter = vi.fn(() => 1), data = {randomSeed: 2}; Object.defineProperty(data, "time", {get: getter});
  expect(() => decode([{...input[0], data}])).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentFormulaEvaluations(input, cells, grid,
    createCommandBudget(resolveCalculationLimits({maxCellReads: 1})))).toThrow("Calculation limit");
});

it("calculates import formulas from explicit inputs without trusting legacy cached results", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "=RAND()"}, {row: 1, col: 0, input: "=A1+1"}, {row: 2, col: 0, input: "=SEQUENCE(1,2)"},
  ]});
  const before = runtime.read().state, editor = new CellEditor<CalculatedCell>(before.calculation.cells["sheet-1"]);
  editor.set(0, 0, {value: {kind: "number", value: 999}});
  const candidate = ownData({...before, evaluation: {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42}, calculation: {...before.calculation,
    cells: {"sheet-1": editor.finish().cells}, formulaEvaluations: {}}});
  const registry = createFormulaEnvironment(FORMULA_FUNCTION_PACKS);
  const entropy = vi.spyOn(Math, "random").mockImplementation(() => {throw new Error("Uncaptured randomness");});
  try {
    const first = prepareDocumentFormulaCalculation(candidate, registry, limits, budget());
    const second = prepareDocumentFormulaCalculation(candidate, registry, limits, budget());
    if (first.status !== "prepared" || second.status !== "prepared") throw new Error("Expected calculation");
    expect(logicalStorageData(first.state.calculation.cells)).toEqual(logicalStorageData(second.state.calculation.cells));
    expect(readStoredCell(first.state.calculation.cells["sheet-1"], 0, 0)).not.toMatchObject({value: {value: {kind: "number", value: 999}}});
    expect(readStoredCell(first.state.calculation.formulaEvaluations["sheet-1"], 0, 0)).toMatchObject({value: {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42}});
    expect(readStoredCell(first.state.calculation.cells["sheet-1"], 2, 1)).toMatchObject({value: {spill: {kind: "child"}}});
    expect(() => prepareDocumentFormulaCalculation(candidate, registry, limits, budget(), {})).toThrow("Missing retained");
    expect(runtime.read().state).toBe(before); expect(entropy).not.toHaveBeenCalled();
  } finally {entropy.mockRestore();}
});
