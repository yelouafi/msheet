import type {CalculationDependencies} from "../model/calculation-dependencies";
import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {WorkbookRuntime} from "../WorkbookRuntime";
import type {WorkbookCommand} from "../index";
import {readStoredCell} from "../internal/cell-store";
import type {FormulaFunctionPack} from "@msheet/formula/function-pack";
const id = "sheet-1", formulaCell = {row: 9, col: 7};
const write = (sheetId: string, writes: {row: number; col: number; input: string}[]): WorkbookCommand => ({kind: "cells.write", sheetId, writes});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});
}
const runtime = (extra: FormulaFunctionPack[] = []) => new WorkbookRuntime({rows: 20, cols: 20, formulaFunctionPacks: [...FORMULA_FUNCTION_PACKS, ...extra]}, () => {});
function reads(instance: WorkbookRuntime) {
  const entry = readStoredCell<CalculationDependencies>(instance.read().state.calculation.dependencies[id], formulaCell.row, formulaCell.col);
  if (!entry.present) throw Error("Expected committed formula dependencies");
  return entry.value;
}
function referencedCells(instance: WorkbookRuntime) {
  const cells = new Set<string>();
  for (const range of reads(instance).values) for (let row = range.top; row <= range.bottom; row++)
    for (let col = range.left; col <= range.right; col++) cells.add(`${range.sheet}!${row},${col}`);
  return cells;
}
async function evaluate(formula: string) {
  const instance = runtime();
  await commit(instance, write(id, [{row: 0, col: 0, input: "1"}, {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "3"},
    {row: 0, col: 1, input: "0"}, {row: 0, col: 2, input: "9"}, {...formulaCell, input: `=${formula}`} ]));
  return instance;
}
it("records the original single-cell dependency", async () => {
  expect(referencedCells(await evaluate("A1 + 1"))).toEqual(new Set(["SHEET1!0,0"]));
});
it("records the original multiple-cell dependencies", async () => {
  expect(referencedCells(await evaluate("A1 + B1"))).toEqual(new Set(["SHEET1!0,0", "SHEET1!0,1"]));
});
it("records the original range membership without expanding the runtime range representation", async () => {
  const instance = await evaluate("SUM(A1:A3)");
  expect(reads(instance).values).toEqual([{sheet: "SHEET1", top: 0, left: 0, bottom: 2, right: 0}]);
  expect(referencedCells(instance)).toEqual(new Set(["SHEET1!0,0", "SHEET1!1,0", "SHEET1!2,0"]));
});
it("records the original cross-sheet reference", async () => {
  const instance = runtime(); await commit(instance, {kind: "sheet.create", name: "Sheet2"});
  await commit(instance, write(id, [{...formulaCell, input: "=Sheet2!A1"}]));
  expect(referencedCells(instance)).toEqual(new Set(["SHEET2!0,0"]));
});
it("records no cell dependency for either original literal formula", async () => {
  for (const formula of ["42", '"hello"']) expect(referencedCells(await evaluate(formula))).toEqual(new Set());
});
it("records nested function reads and replaces inactive branch dependencies when the condition changes", async () => {
  const instance = await evaluate("SUM(A1:A3) + IF(B1 > 0, B1, C1)");
  const initial = referencedCells(instance);
  for (const cell of ["SHEET1!0,0", "SHEET1!0,1", "SHEET1!0,2"]) expect(initial).toContain(cell);
  expect(instance.snapshot().cell(id, formulaCell)?.value).toEqual({kind: "number", value: 15});
  await commit(instance, write(id, [{row: 0, col: 1, input: "1"}]));
  expect(referencedCells(instance)).not.toContain("SHEET1!0,2");
  expect(instance.snapshot().cell(id, formulaCell)?.value).toEqual({kind: "number", value: 7});
});
it("resolves a workbook-scoped name into the original three-cell membership", async () => {
  const instance = runtime(); await commit(instance, {kind: "sheet.create", name: "Sheet2"});
  await commit(instance, {kind: "name.setRange", name: "Sales", sheetId: "sheet-2", start: {row: 0, col: 0}, end: {row: 2, col: 0}});
  await commit(instance, write(id, [{...formulaCell, input: "=SUM(Sales)"}]));
  expect(referencedCells(instance)).toEqual(new Set(["SHEET2!0,0", "SHEET2!1,0", "SHEET2!2,0"]));
  expect(reads(instance).names).toContainEqual({name: "SALES", qualifier: null, sheetId: id});
});
it("keeps a lambda parameter named Sales separate from the workbook name", async () => {
  const instance = runtime(); await commit(instance, {kind: "sheet.create", name: "Sheet2"});
  await commit(instance, {kind: "name.setRange", name: "Sales", sheetId: "sheet-2", start: {row: 9, col: 9}});
  await commit(instance, write("sheet-2", [{row: 9, col: 9, input: "99"}]));
  await commit(instance, write(id, [{row: 0, col: 0, input: "1"}, {row: 1, col: 0, input: "2"}, {...formulaCell, input: "=MAP(A1:A2,LAMBDA(Sales,Sales*2))"}]));
  expect(referencedCells(instance)).toEqual(new Set(["SHEET1!0,0", "SHEET1!1,0"]));
  expect(reads(instance).names.some(name => name.name === "SALES")).toBe(false);
  expect(instance.snapshot().cell(id, formulaCell)?.value).toEqual({kind: "number", value: 2});
  expect(instance.snapshot().cell(id, {row: 10, col: 7})?.value).toEqual({kind: "number", value: 4});
});
function traced() {
  const calls: string[] = [];
  const pack: FormulaFunctionPack = {functions: ["A", "B", "C", "D"].map(label => ({id: `TRACE_${label}`, canonicalName: `TRACE_${label}`, category: "test",
    impl: () => {calls.push(label); return {kind: "number" as const, value: 1};}}))};
  return {instance: runtime([pack]), calls};
}
it("evaluates the original chain in dependency order", async () => {
  const {instance, calls} = traced();
  await commit(instance, write(id, [{row: 0, col: 0, input: "=B1+TRACE_A()"}, {row: 0, col: 1, input: "=C1+TRACE_B()"}, {row: 0, col: 2, input: "=TRACE_C()"}]));
  expect(calls).toEqual(["C", "B", "A"]);
  expect(instance.snapshot().cell(id, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 3});
});
it("evaluates the original diamond after its shared dependency", async () => {
  const {instance, calls} = traced();
  await commit(instance, write(id, [{row: 0, col: 0, input: "=B1+C1+TRACE_A()"}, {row: 0, col: 1, input: "=D1+TRACE_B()"}, {row: 0, col: 2, input: "=D1+TRACE_C()"}, {row: 0, col: 3, input: "=TRACE_D()"}]));
  expect(calls).toHaveLength(4); expect(calls.indexOf("D")).toBeLessThan(calls.indexOf("B")); expect(calls.indexOf("D")).toBeLessThan(calls.indexOf("C"));
  expect(calls.indexOf("B")).toBeLessThan(calls.indexOf("A")); expect(calls.indexOf("C")).toBeLessThan(calls.indexOf("A"));
  expect(instance.snapshot().cell(id, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 5});
});
it("detects both members of the original two-cell cycle", async () => {
  const instance = runtime(); await commit(instance, write(id, [{row: 0, col: 0, input: "=B1"}, {row: 0, col: 1, input: "=A1"}]));
  for (const col of [0, 1]) expect(instance.snapshot().cell(id, {row: 0, col})?.value).toMatchObject({kind: "error", type: "#CYCLE!"});
});
it("detects the original self-reference", async () => {
  const instance = runtime(); await commit(instance, write(id, [{row: 0, col: 0, input: "=A1"}]));
  expect(instance.snapshot().cell(id, {row: 0, col: 0})?.value).toMatchObject({kind: "error", type: "#CYCLE!"});
});
it("settles the independent node while preserving the original two-node cycle", async () => {
  const {instance, calls} = traced();
  await commit(instance, write(id, [{row: 0, col: 0, input: "=B1"}, {row: 0, col: 1, input: "=A1"}, {row: 0, col: 2, input: "=TRACE_C()"}]));
  expect(calls).toEqual(["C"]);
  for (const col of [0, 1]) expect(instance.snapshot().cell(id, {row: 0, col})?.value).toMatchObject({kind: "error", type: "#CYCLE!"});
  expect(instance.snapshot().cell(id, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 1});
});
