import { expect, it, vi } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { createFormulaEnvironment } from "../formula-environment";
import { reconstructDocumentFormulas } from "../reconstruct-document-formulas";
import { decodeDocumentFormulaEvaluations } from "../features/document-formula-evaluations";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { ownData } from "../internal/owned-data";
import { CellEditor, readStoredCell } from "../internal/cell-store";
import type { AuthoredCell, CalculatedCell, FormulaEvaluationInput } from "../model/workbook";

const limits = resolveCalculationLimits(), budget = () => createCalculationBudget(limits);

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
    const prepared = reconstructDocumentFormulas(candidate, registry, limits, budget());
    if (prepared.status !== "prepared") throw new Error(`Unexpected ${prepared.status}`);
    expect(prepared.state.calculation.cells).toEqual(calculated.calculation.cells);
    expect(prepared.state.calculation.dependencies).toEqual(calculated.calculation.dependencies);
    expect(prepared.state.calculation.formulaEvaluations).toEqual(calculated.calculation.formulaEvaluations);
    expect(readStoredCell(prepared.state.calculation.programs["sheet-1"], 3, 0).present).toBe(true);
    expect(prepared.state.calculation.readIndex).not.toEqual({});
    expect(entropy).not.toHaveBeenCalled();
    expect(() => reconstructDocumentFormulas(ownData({...candidate, calculation: {...candidate.calculation, formulaEvaluations: {}}}),
      registry, limits, budget())).toThrow("Missing retained");
  } finally {entropy.mockRestore();}
});

it("requires exact formula ownership and owns decoded evaluation records", () => {
  const authored = new CellEditor<AuthoredCell>(null);
  authored.set(0, 0, {content: {kind: "formula", formula: "=BROKEN("}});
  authored.set(1, 0, {content: {kind: "literal", input: "1", value: {kind: "number", value: 1}}});
  const cells = authored.finish().cells, grid = {rows: 10, cols: 10};
  const input = [{row: 0, col: 0, data: {time: 100, randomSeed: 2}}];
  const decode = (value: unknown) => decodeDocumentFormulaEvaluations(value, cells, grid, budget());
  const owned = decode(input); input[0].data.time = 200;
  expect(readStoredCell(owned, 0, 0)).toMatchObject({value: {time: 100}});
  for (const invalid of [[], [...input, input[0]], [...input, {row: 1, col: 0, data: input[0].data}],
    [...input, {row: 2, col: 0, data: input[0].data}], [{...input[0], data: {time: 1.5, randomSeed: 2}}]]) {
    expect(() => decode(invalid)).toThrow(TypeError);
  }
  const getter = vi.fn(() => 1), data = {randomSeed: 2}; Object.defineProperty(data, "time", {get: getter});
  expect(() => decode([{...input[0], data}])).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentFormulaEvaluations(input, cells, grid,
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toThrow("Calculation limit");
});

it("rejects tampered or missing saved spill results without changing the runtime", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=SEQUENCE(2,2)"}]});
  const state = runtime.read().state, registry = createFormulaEnvironment(FORMULA_FUNCTION_PACKS);
  for (const mutate of [
    (editor: CellEditor<CalculatedCell>) => {editor.delete(0, 0);},
    (editor: CellEditor<CalculatedCell>) => {editor.delete(1, 1);},
    (editor: CellEditor<CalculatedCell>) => {editor.set(1, 1, {value: {kind: "number", value: 999}, spill: {kind: "child", anchor: {row: 0, col: 0}}});},
    (editor: CellEditor<CalculatedCell>) => {editor.set(9, 9, {value: null});},
  ]) {
    const editor = new CellEditor<CalculatedCell>(state.calculation.cells["sheet-1"]);
    mutate(editor);
    const candidate = ownData({...state, calculation: {...state.calculation, cells: {"sheet-1": editor.finish().cells}}});
    expect(() => reconstructDocumentFormulas(candidate, registry, limits, budget())).toThrow(TypeError);
  }
  const sheet = state.document.sheets["sheet-1"];
  expect(() => reconstructDocumentFormulas(ownData({...state, document: {...state.document,
    sheets: {"sheet-1": {...sheet, gridRows: 1, gridCols: 1}}}}), registry, limits, budget())).toThrow("saved grid");
  expect(runtime.read().state).toBe(state);
  expect(reconstructDocumentFormulas(state, registry, limits, budget()).status).toBe("prepared");
});

it("allows absent literal caches while checking present values", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "12"}, {row: 1, col: 0, input: "=A1+1"}]});
  const state = runtime.read().state, registry = createFormulaEnvironment([]);
  const editor = new CellEditor<CalculatedCell>(state.calculation.cells["sheet-1"]); editor.delete(0, 0);
  const candidate = ownData({...state, calculation: {...state.calculation, cells: {"sheet-1": editor.finish().cells}}});
  expect(reconstructDocumentFormulas(candidate, registry, limits, budget()).status).toBe("prepared");
  const invalid = new CellEditor<CalculatedCell>(state.calculation.cells["sheet-1"]); invalid.set(0, 0, {value: null});
  expect(() => reconstructDocumentFormulas(ownData({...state, calculation: {...state.calculation,
    cells: {"sheet-1": invalid.finish().cells}}}), registry, limits, budget())).toThrow(TypeError);
});

it("rejects automatic Pivot cycles even when rebuilt and saved numbers agree", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "0"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "onSourceChange"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  const state = runtime.read().state, owner = state.document.pivotTables["pivot-1"], result = state.calculation.pivots[owner.id];
  const numeric = result.layout.cells.find(cell => cell.value && typeof cell.value === "object" && cell.value.kind === "number")!;
  const column = String.fromCharCode(65 + owner.anchor.col + numeric.offset.col), row = owner.anchor.row + numeric.offset.row + 1;
  const sheet = state.document.sheets["sheet-1"], cells = new CellEditor<AuthoredCell>(sheet.cells);
  cells.set(1, 0, {content: {kind: "formula", formula: `=${column}${row}`}});
  const evaluations = new CellEditor<FormulaEvaluationInput>(null); evaluations.set(1, 0, state.evaluation);
  const candidate = ownData({...state, document: {...state.document, sheets: {"sheet-1": {...sheet, cells: cells.finish().cells}}},
    calculation: {...state.calculation, formulaEvaluations: {"sheet-1": evaluations.finish().cells}}});
  expect(() => reconstructDocumentFormulas(candidate, createFormulaEnvironment([]), limits, budget())).toThrow("dependency cycle");
  expect(runtime.read().state).toBe(state);
});

it("calculates import formulas from explicit inputs without trusting legacy cached results", async () => {
  const {prepareDocumentFormulaCalculation} = await import("../prepare-document-formula-calculation");
  const runtime = new WorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "=RAND()"}, {row: 1, col: 0, input: "=A1+1"}, {row: 2, col: 0, input: "=SEQUENCE(1,2)"},
  ]});
  const before = runtime.read().state, editor = new CellEditor<CalculatedCell>(before.calculation.cells["sheet-1"]);
  editor.set(0, 0, {value: {kind: "number", value: 999}});
  const candidate = ownData({...before, evaluation: {time: 1000, randomSeed: 42}, calculation: {...before.calculation,
    cells: {"sheet-1": editor.finish().cells}, formulaEvaluations: {}}});
  const registry = createFormulaEnvironment(FORMULA_FUNCTION_PACKS);
  const entropy = vi.spyOn(Math, "random").mockImplementation(() => {throw new Error("Uncaptured randomness");});
  try {
    const first = prepareDocumentFormulaCalculation(candidate, registry, limits, budget());
    const second = prepareDocumentFormulaCalculation(candidate, registry, limits, budget());
    if (first.status !== "prepared" || second.status !== "prepared") throw new Error("Expected calculation");
    expect(first.state.calculation.cells).toEqual(second.state.calculation.cells);
    expect(readStoredCell(first.state.calculation.cells["sheet-1"], 0, 0)).not.toMatchObject({value: {value: {kind: "number", value: 999}}});
    expect(readStoredCell(first.state.calculation.formulaEvaluations["sheet-1"], 0, 0)).toMatchObject({value: {time: 1000, randomSeed: 42}});
    expect(readStoredCell(first.state.calculation.cells["sheet-1"], 2, 1)).toMatchObject({value: {spill: {kind: "child"}}});
    expect(() => reconstructDocumentFormulas(candidate, registry, limits, budget())).toThrow("Missing retained");
    expect(runtime.read().state).toBe(before); expect(entropy).not.toHaveBeenCalled();
  } finally {entropy.mockRestore();}
});
