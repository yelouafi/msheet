import {expect, it} from "vitest";
import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {moveNameFormulaBindings} from "../features/move-name-formula-bindings";
import {createMoveFormulaNameScope} from "../features/move-formula-name-scope";
import {createNameFormulaReader} from "../features/name-formula-reader";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {AuthoredName} from "../model/workbook";
import {ownData} from "../internal/owned-data";
import {decodeDocumentNameBindings} from "../features/document-name-bindings";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const registry = createFormulaFunctionRegistry([], {includeDefaultPacks: false});
const source = {id: "s", name: "Source", rows: 10, cols: 10}, target = {...source, id: "t", name: "Target"}, local = {...source, id: "r", name: "Reference"};
const name = (): AuthoredName => ({name: "Value", refersTo: "=A1+Z9", sheetId: "s", baseCell: {row: 0, col: 0}, start: {row: 0, col: 0}, end: {row: 0, col: 0}});
const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 0}};
const move = (cross = false) => ({bounds, start: cross ? {row: 5, col: 2} : {row: 1, col: 0},
  nameScope: createMoveFormulaNameScope([], [source, target, local], "s", cross ? "t" : "s", null, budget())});
const read = (defined: Parameters<ReturnType<typeof createNameFormulaReader>["resolve"]>[0], sheetId: string, row: number, col = 0) =>
  createNameFormulaReader(budget(), registry).resolve(defined, {sheetId, cell: {row, col}});

it("retains vacated callers and overlays exact moved histories for an overlapping move", () => {
  const original = ownData(name()), bindings = moveNameFormulaBindings(original, [source], move(), budget(), registry);
  const next = {...original, formulaBindings: bindings};
  expect(read(next, "s", 0)).toBe("=A2+Z9");
  expect(read(next, "s", 1)).toBe("=A2+Z9");
  expect(read(next, "s", 2)).toBe("=A3+Z10");
  expect(read(next, "s", 3)).toBe("=A4+Z12");
  expect(read(next, "s", 9, 9)).toBe("=J10+AI18");
  expect(original.formulaBindings).toBeUndefined();
});

it("preserves independent workbook-scoped callers across sheets and serialization", () => {
  const original = ownData(name()), bindings = moveNameFormulaBindings(original, [source, target], move(true), budget(), registry);
  const next = {...original, formulaBindings: decodeDocumentNameBindings(JSON.parse(JSON.stringify(bindings)), original,
    Object.fromEntries([source, target].map(caller => [caller.id, {name: caller.name, gridRows: caller.rows, gridCols: caller.cols}])), budget())};
  expect(bindings.map(item => item.callerSheetId)).toEqual(["s", "t"]);
  expect(read(next, "t", 5, 2)).toBe("=C6+Source!Z9");
  expect(read(next, "t", 0)).toBe("=A1+Z9");
  expect(read(next, "s", 0)).toBe("=Target!C6+Z9");
});

it("keeps local name reference scope independent of both the source and destination caller sheets", () => {
  const original = ownData({...name(), scope: {kind: "worksheet" as const, sheetId: "r"}});
  const next = {...original, formulaBindings: moveNameFormulaBindings(original, [source, target, local], move(true), budget(), registry)};
  expect(read(next, "t", 5, 2)).toBe("=A1+Z9");
  expect(read(next, "r", 0)).toBe("=A1+Z9");
  expect(read(next, "s", 0)).toBe("=A1+Z9");
});

it("composes an earlier move without flattening original caller coordinates", () => {
  const original = ownData(name());
  const first = {...original, formulaBindings: moveNameFormulaBindings(original, [source], move(), budget(), registry)};
  const secondMove = {...move(), bounds: {topLeft: {row: 1, col: 0}, bottomRight: {row: 2, col: 0}}, start: {row: 4, col: 4}};
  const next = {...first, formulaBindings: moveNameFormulaBindings(first, [source], secondMove, budget(), registry)};
  expect(read(next, "s", 4, 4)).toBe("=E5+Z9");
  expect(read(next, "s", 5, 4)).toBe("=E6+Z10");
  expect(read(first, "s", 1)).toBe("=A2+Z9");
});

it("rejects missing callers, incomplete histories, interior partial references and exhausted work", () => {
  const original = ownData(name());
  expect(() => moveNameFormulaBindings(original, [source, source], move(), budget(), registry)).toThrow(/catalog/);
  expect(() => moveNameFormulaBindings(original, [target], move(true), budget(), registry)).toThrow(/host/);
  expect(() => moveNameFormulaBindings({...original, formulaBindings: []}, [source], move(), budget(), registry)).toThrow(/history/);
  const captured = {...original, formulaBindings: moveNameFormulaBindings(original, [source], move(), budget(), registry)};
  expect(() => moveNameFormulaBindings(captured, [{...source, rows: 11}], move(), budget(), registry)).toThrow(/coverage/);
  expect(() => moveNameFormulaBindings({...original, refersTo: "=SUM(A1:A2)"}, [source],
    {...move(), bounds: {topLeft: {row: 4, col: 0}, bottomRight: {row: 5, col: 0}}, start: {row: 0, col: 2}}, budget(), registry)).toThrow(/partial/i);
  expect(() => moveNameFormulaBindings(original, [source], move(), budget({maxCellReads: 10}), registry)).toThrow(/maxCellReads/);
  expect(original.formulaBindings).toBeUndefined();
});

it("keeps million-row absolute caller programs sparse", () => {
  const caller = {...source, rows: 1_000_000, cols: 1}, original = ownData({...name(), refersTo: "=$A$1"});
  const bindings = moveNameFormulaBindings(original, [caller], move(),
    budget({maxCellReads: 500, maxMaterializedCells: 500, maxDependencyEdges: 500}), registry);
  expect(bindings[0].bindings.length).toBeLessThanOrEqual(3);
  expect(read({...original, formulaBindings: bindings}, "s", 999_999)).toBe("=$A$2");
});
