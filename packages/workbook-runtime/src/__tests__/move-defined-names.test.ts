import {expect, it} from "vitest";
import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {moveDefinedNames} from "../features/move-defined-names";
import {createMoveFormulaNameScope} from "../features/move-formula-name-scope";
import {createNameFormulaReader} from "../features/name-formula-reader";
import {decodeDocumentNameBindings} from "../features/document-name-bindings";
import {prepareNameGridGrowth} from "../features/name-grid-growth";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {ownData} from "../internal/owned-data";
import type {AuthoredName} from "../model/workbook";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const registry = createFormulaFunctionRegistry([], {includeDefaultPacks: false});
const source = {id: "s", name: "Source", rows: 10, cols: 10}, target = {...source, id: "t", name: "Target"}, reference = {...source, id: "r", name: "Reference"};
const formula = (): AuthoredName => ({name: "Value", sheetId: "s", start: {row: 0, col: 0}, end: {row: 0, col: 0}, baseCell: {row: 0, col: 0}, refersTo: "=A1+Z9", comment: "Keep"});
const move = () => ({bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 0}}, start: {row: 5, col: 2},
  nameScope: createMoveFormulaNameScope([], [source, target, reference], "s", "t", null, budget())});
const read = (name: Parameters<ReturnType<typeof createNameFormulaReader>["resolve"]>[0], sheetId: string, row: number, col: number) =>
  createNameFormulaReader(budget(), registry).resolve(name, {sheetId, cell: {row, col}});

it("combines direct targets, current definitions and independent historical callers", () => {
  const original = ownData({VALUE: formula(), DIRECT: {name: "Direct", sheetId: "s", start: {row: 1, col: 0}, end: {row: 0, col: 0}}});
  const next = moveDefinedNames(original, [source, target], move(), budget(), registry);
  expect(next.DIRECT).toMatchObject({sheetId: "t", start: {row: 6, col: 2}, end: {row: 5, col: 2}});
  expect(next.VALUE).toMatchObject({refersTo: "=Target!C6+Z9", sheetId: "s", baseCell: {row: 0, col: 0}, comment: "Keep"});
  expect(read(next.VALUE, "t", 5, 2)).toBe("=C6+Source!Z9");
  expect(read(next.VALUE, "t", 0, 0)).toBe("=A1+Z9");
  expect(read(next.VALUE, "s", 0, 0)).toBe("=Target!C6+Z9");
  expect(decodeDocumentNameBindings(JSON.parse(JSON.stringify(next.VALUE.formulaBindings)), next.VALUE,
    {s: {name: "Source", gridRows: 10, gridCols: 10}, t: {name: "Target", gridRows: 10, gridCols: 10}}, budget())).toEqual(next.VALUE.formulaBindings);
  expect(original.VALUE.formulaBindings).toBeUndefined();
});

it("uses a local definition's scope sheet instead of its authoring or caller sheet", () => {
  const original = ownData({VALUE: {...formula(), scope: {kind: "worksheet" as const, sheetId: "r"}}});
  const next = moveDefinedNames(original, [source, target, reference], move(), budget(), registry);
  expect(next.VALUE.refersTo).toBe("=A1+Z9");
  expect(next.VALUE.scope).toEqual({kind: "worksheet", sheetId: "r"});
  expect(read(next.VALUE, "t", 5, 2)).toBe("=A1+Z9");
});

it("rejects later invalid formula owners without exposing earlier target changes", () => {
  const original = ownData({DIRECT: {name: "Direct", sheetId: "s", start: {row: 0, col: 0}, end: {row: 0, col: 0}},
    VALUE: {...formula(), refersTo: "=SUM(A1:A3)"}});
  expect(() => moveDefinedNames(original, [source, target], move(), budget(), registry)).toThrow(/partial/i);
  expect(original.DIRECT.sheetId).toBe("s");
  expect(() => moveDefinedNames({VALUE: formula()}, [source, target], move(), budget({maxCellReads: 5}), registry)).toThrow(/maxCellReads/);
});

it("accepts explicitly settled grid growth while preserving earlier move history", () => {
  const original = ownData({VALUE: formula()}), first = moveDefinedNames(original, [source, target], move(), budget(), registry);
  const grids = {s: {gridRows: 10, gridCols: 10}, t: {gridRows: 10, gridCols: 10}};
  const grown = prepareNameGridGrowth(first, grids, {...grids, t: {gridRows: 12, gridCols: 10}}, budget());
  const next = moveDefinedNames(grown, [source, {...target, rows: 12}], {...move(), start: {row: 10, col: 2}}, budget(), registry);
  expect(next.VALUE.formulaBindings).toHaveLength(2);
  expect(read(next.VALUE, "t", 11, 9)).toBe("=J12+AI20");
});
