import {copySheetFormulaBindings} from "../features/sheet-copy-bindings";
import {expect, it} from "vitest";
import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {createMoveFormulaNameScope} from "../features/move-formula-name-scope";
import {decodeDocumentFormulaBinding} from "../features/document-formula-binding";
import {readStructuralFormulaBinding, extendStructuralFormulaBindings, renameStructuralFormulaBindings,
  deleteStructuralFormulaBindingSheet} from "../features/structural-formula-bindings";
import type {StructuralFormulaBinding} from "../model/rule-formula-binding";
import {ownData} from "../internal/owned-data";
import {AxisSplice} from "../internal/axis-splice";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const registry = createFormulaFunctionRegistry([], {includeDefaultPacks: false});
const source = {id: "a", name: "Source"}, target = {id: "b", name: "Target"};
const grid = {rows: 100, cols: 100};
const saved = (value: unknown) => JSON.parse(JSON.stringify(value));
function binding(crossSheet = false): StructuralFormulaBinding {
  const host = crossSheet ? target : source;
  return ownData({range: {start: {row: 3, col: 3}, end: {row: 4, col: 3}},
    basis: {formula: "=A1+$A$1+Z9", anchor: {row: 0, col: 0}, host, target: source},
    transforms: [{kind: "move", sourceRange: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, targetStart: {row: 3, col: 3}, relocate: true,
      nameScope: createMoveFormulaNameScope([], [source, target], source.id, host.id, null, budget())}]});
}
const read = (value: StructuralFormulaBinding, row = value.range.start.row) =>
  readStructuralFormulaBinding(value, {row, col: value.range.start.col}, budget(), registry);

it("replays moved relative instances while fixed references retain their original coordinates", () => {
  const original = binding();
  expect(read(original, 3)).toBe("=D4+$D$4+Z9");
  expect(read(original, 4)).toBe("=D5+$D$4+Z10");
  const decoded = decodeDocumentFormulaBinding(saved(original), source.id, grid, budget());
  expect(decoded).toEqual(original);
  expect(read(decoded, 4)).toBe("=D5+$D$4+Z10");
});

it("replays earlier copy displacement before applying move reference semantics", () => {
  const original = binding();
  const step = original.transforms[0];
  if (step.kind !== "move") throw new Error("fixture");
  const moved = ownData({...original, range: {start: {row: 5, col: 3}, end: {row: 6, col: 3}}, transforms: [
    {kind: "translate" as const, axis: "row" as const, sourceStart: 0, destinationStart: 3},
    {...step, sourceRange: {start: {row: 3, col: 0}, end: {row: 4, col: 1}}, targetStart: {row: 5, col: 3}},
  ]});
  expect(read(moved, 5)).toBe("=D6+$A$1+Z12");
  expect(read(moved, 6)).toBe("=D7+$A$1+Z13");
  expect(read(decodeDocumentFormulaBinding(saved(moved), source.id, grid, budget()), 6)).toBe(read(moved, 6));
});

it("keeps source-local names and fixed sheet references across move, rename, deletion and round-trip", () => {
  const original = binding(true), step = original.transforms[0];
  if (step.kind !== "move") throw new Error("fixture");
  const moved = ownData({...original, basis: {...original.basis, formula: "=A1+Z9+Rate"}, transforms: [{...step,
    nameScope: createMoveFormulaNameScope([{name: "Rate", scope: {kind: "worksheet", sheetId: "a"}}], [source, target], "a", "b", null, budget())}]});
  expect(read(moved)).toBe("=D4+Source!Z9+Source!Rate");
  expect(() => readStructuralFormulaBinding(moved, moved.range.start, budget())).toThrow(/function registry/);
  const extended = extendStructuralFormulaBindings([moved], source, "row", new AxisSplice("insert", 100, 5, 1), budget())[0];
  expect(read(extended)).toBe("=D4+Source!Z10+Source!Rate");
  const renamed = renameStructuralFormulaBindings([extended], source.id, source.name, "Input Data", budget())[0];
  expect(read(renamed)).toBe("=D4+'Input Data'!Z10+'Input Data'!Rate");
  const decoded = decodeDocumentFormulaBinding(saved(renamed), target.id, grid, budget());
  expect(read(decoded)).toBe(read(renamed));
  const deleted = deleteStructuralFormulaBindingSheet([decoded], source.id, "Input Data", budget())[0];
  expect(read(deleted)).toBe("=D4+#REF!+#REF!");
  expect(decodeDocumentFormulaBinding(saved(deleted), target.id, grid, budget())).toEqual(deleted);
});

it("updates references in a retained rule without moving its host or changing its name scope", () => {
  const original = binding(true), step = original.transforms[0];
  if (step.kind !== "move") throw new Error("fixture");
  const host = {id: "c", name: "Refs"}, point = {row: 9, col: 9};
  const retained = ownData({range: {start: point, end: point}, basis: {formula: "=Source!A1+A1+Rate", anchor: point, host, target: source},
    transforms: [{...step, relocate: false}]});
  expect(read(retained)).toBe("=Target!D4+A1+Rate");
  expect(read(decodeDocumentFormulaBinding(saved(retained), host.id, grid, budget()))).toBe(read(retained));
});

it("rejects invalid persisted geometry, transitions and scope data without invoking accessors", () => {
  const original = binding(true);
  const corruptions = [
    (value: any) => {value.transforms[0].targetStart.row = Number.MAX_SAFE_INTEGER - 1;},
    (value: any) => {value.transforms[0].sourceRange.end.row = -1;},
    (value: any) => {value.transforms[0].relocate = "true";},
    (value: any) => {value.transforms[0].nameScope.targetSheetId = "wrong";},
    (value: any) => {value.range.end.row = 10;},
    (value: any) => {value.transforms[0].nameScope.sourceLocalNames = ["Rate", "RATE"];},
    (value: any) => {value.transforms[0].nameScope.unresolvedSourceNames = ["Rate"]; value.transforms[0].nameScope.shadowedWorkbookNames = ["rate"];},
    (value: any) => {value.transforms[0].nameScope.workbookQualifier = "target";},
    (value: any) => {value.transforms[0].nameScope.extra = 1;},
    (value: any) => {delete value.transforms[0].nameScope.sourceLocalNames;},
  ];
  for (const corrupt of corruptions) {
    const value = saved(original); corrupt(value);
    expect(() => decodeDocumentFormulaBinding(value, target.id, grid, budget())).toThrow();
  }
  let reads = 0;
  const value = saved(original);
  Object.defineProperty(value.transforms[0].nameScope, "sourceLocalNames", {get() {reads++; return [];}});
  expect(() => decodeDocumentFormulaBinding(value, target.id, grid, budget())).toThrow();
  expect(reads).toBe(0);
  expect(read(original)).toBe("=D4+$D$4+Source!Z9");
});

it("rejects partial reference replay and bounds decoding and evaluation work", () => {
  const original = binding(), partial = {...original, basis: {...original.basis, formula: "=SUM(A1:C3)"}};
  expect(() => read(partial)).toThrow(/partially intersects/);
  expect(() => decodeDocumentFormulaBinding(saved(original), source.id, grid,
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 1})))).toThrow(/maxExpressionSteps/);
  expect(() => readStructuralFormulaBinding(original, original.range.start,
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 1})), registry)).toThrow(/maxExpressionSteps/);
});


it("round-trips sheet copies of same-sheet and cross-sheet moved callers", () => {
  for (const crossSheet of [false, true]) {
    const original = binding(crossSheet), currentHost = crossSheet ? target : source;
    const copied = copySheetFormulaBindings([original], {source: currentHost,
      target: {id: "copy", name: "Copy"}, tables: [], pivotIds: {}}, budget())[0];
    const decoded = decodeDocumentFormulaBinding(saved(copied), "copy", grid, budget());
    expect(read(decoded, 3)).toBe(crossSheet ? "=D4+$D$4+Source!Z9" : "=D4+$D$4+Z9");
    expect(read(decoded, 4)).toBe(crossSheet ? "=D5+$D$4+Source!Z10" : "=D5+$D$4+Z10");
    expect(decoded.transforms[0]).toMatchObject({nameScope: {
      sourceSheetId: crossSheet ? source.id : "copy", targetSheetId: "copy",
      sourceSheetName: source.name, targetSheetName: currentHost.name}});
    expect(original.transforms[0]).toMatchObject({nameScope: {targetSheetId: currentHost.id}});
  }
});
