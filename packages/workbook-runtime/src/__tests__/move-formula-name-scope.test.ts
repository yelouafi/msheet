import {expect, it} from "vitest";
import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {createMoveFormulaNameScope, rewriteMovedFormulaNames} from "../features/move-formula-name-scope";
import {moveRangeCells} from "../features/move-range-cells";
import {CellEditor, readStoredCell} from "../internal/cell-store";
import type {AuthoredCell} from "../model/workbook";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const sheets = [{id: "a", name: "Input Data"}, {id: "b", name: "Report"}];
const local = (name: string, sheetId: string) => ({name, scope: {kind: "worksheet" as const, sheetId}});
const names = [local("Rate", "a"), local("rate", "b"), {name: "Tax"}, local("TAX", "b"), {name: "Unshadowed"}];
const registry = createFormulaFunctionRegistry([aggregates], {includeDefaultPacks: false});

it("qualifies source-local names and shadowed workbook names without changing other references", () => {
  const scope = createMoveFormulaNameScope(names, sheets, "a", "b", "Budget.xlsx", budget());
  expect(scope.sourceLocalNames).toEqual(["Rate"]); expect(scope.shadowedWorkbookNames).toEqual(["Tax"]);
  expect(rewriteMovedFormulaNames('=Rate+Tax+Unshadowed+Other!Rate+"Rate"+Table1[Tax]', scope, budget(), registry))
    .toBe('=\'Input Data\'!Rate+\'Budget.xlsx\'!Tax+Unshadowed+Other!Rate+"Rate"+Table1[Tax]');
  expect(Object.isFrozen(scope.sourceLocalNames)).toBe(true);
});

it("preserves a shadowed global name without an unambiguous workbook label", () => {
  for (const workbookName of [null, "", " report ", "INPUT DATA"]) {
    const scope = createMoveFormulaNameScope(names, sheets, "a", "b", workbookName, budget());
    expect(scope.workbookQualifier).toBeNull();
    expect(rewriteMovedFormulaNames("=Tax+1", scope, budget(), registry)).toBe("=[0]!Tax+1");
    expect(rewriteMovedFormulaNames('=Rate+"Tax"', scope, budget(), registry)).toBe('=\'Input Data\'!Rate+"Tax"');
    expect(rewriteMovedFormulaNames("=LET(Tax,1,Tax+1)", scope, budget(), registry)).toBe("=LET(Tax,1,Tax+1)");
  }
});

it("preserves lexical variables and built-in calls while qualifying free local references", () => {
  const scope = createMoveFormulaNameScope([...names, local("SUM", "a")], sheets, "a", "b", "Budget", budget());
  expect(rewriteMovedFormulaNames("=SUM(Rate)+LAMBDA(Rate,Rate+Tax)(2)+LET(x,Rate,Rate,x+1,Rate+Tax)", scope, budget(), registry))
    .toBe("=SUM('Input Data'!Rate)+LAMBDA(Rate,Rate+Budget!Tax)(2)+LET(x,'Input Data'!Rate,Rate,x+1,Rate+Budget!Tax)");
  expect(rewriteMovedFormulaNames("=SUM+1", scope, budget(), registry)).toBe("='Input Data'!SUM+1");
  expect(rewriteMovedFormulaNames("=SUM(1)", scope, budget(), createFormulaFunctionRegistry([], {includeDefaultPacks: false})))
    .toBe("='Input Data'!SUM(1)");
});

it("keeps source local precedence over a same-named workbook definition and ignores same-host moves", () => {
  const catalog = [...names, local("Tax", "a")];
  const scope = createMoveFormulaNameScope(catalog, sheets, "a", "b", null, budget());
  expect(scope.shadowedWorkbookNames).toEqual([]);
  expect(rewriteMovedFormulaNames("=Tax+Rate", scope, budget(), registry)).toBe("='Input Data'!Tax+'Input Data'!Rate");
  const same = createMoveFormulaNameScope(names, sheets, "a", "a", null, budget());
  expect(rewriteMovedFormulaNames("=Tax+Rate", same, budget(), registry)).toBe("=Tax+Rate");
});

it("keeps a missing source name unresolved when the destination defines a local with that spelling", () => {
  const scope = createMoveFormulaNameScope([local("Missing", "b")], sheets, "a", "b", null, budget());
  expect(scope.unresolvedSourceNames).toEqual(["Missing"]);
  expect(rewriteMovedFormulaNames("=Missing+1", scope, budget(), registry)).toBe("='Input Data'!Missing+1");
  expect(rewriteMovedFormulaNames("=LET(Missing,1,Missing)", scope, budget(), registry)).toBe("=LET(Missing,1,Missing)");
});

it("integrates scope preservation with coordinate movement and rejects stale scope plans", () => {
  const cells = new CellEditor<AuthoredCell>(null);
  cells.set(0, 0, {content: {kind: "formula", formula: "=A1+Z9+Rate+Tax"}, note: {author: "Ada", text: "note"}});
  const source = {...sheets[0], rows: 20, cols: 30, cells: cells.finish().cells};
  const target = {...sheets[1], rows: 20, cols: 30, cells: null};
  const scope = createMoveFormulaNameScope(names, sheets, "a", "b", "Budget", budget());
  const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}}, start = {row: 2, col: 2};
  const result = moveRangeCells([source, target], "a", "b", bounds, start, budget(), scope, registry);
  const moved = readStoredCell(result.find(item => item.sheetId === "b")!.cells, 2, 2);
  expect(moved.present && moved.value).toEqual({content: {kind: "formula", formula: "=C3+'Input Data'!Z9+'Input Data'!Rate+Budget!Tax"},
    note: {author: "Ada", text: "note"}});
  expect(() => moveRangeCells([source, target], "a", "b", bounds, start, budget(), {...scope, sourceSheetName: "Renamed"}, registry)).toThrow(/stale/);
  expect(() => moveRangeCells([source, target], "a", "b", bounds, start, budget(), {...scope, targetSheetId: "other"}, registry)).toThrow(/does not match/);
  const unlabeled = moveRangeCells([source, target], "a", "b", bounds, start, budget(), {...scope, workbookQualifier: null}, registry);
  expect(readStoredCell(unlabeled.find(item => item.sheetId === "b")!.cells, 2, 2)).toMatchObject({
    present: true, value: {content: {formula: "=C3+'Input Data'!Z9+'Input Data'!Rate+[0]!Tax"}}});
  expect(readStoredCell(source.cells, 0, 0).present).toBe(true); expect(target.cells).toBeNull();
});

it("bounds scope capture and name rewriting before expanding formulas", () => {
  expect(() => createMoveFormulaNameScope(names, sheets, "a", "missing", null, budget())).toThrow(/existing/);
  expect(() => createMoveFormulaNameScope(names, sheets, "a", "b", null,
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toThrow(/maxCellReads/);
  const scope = createMoveFormulaNameScope(names, sheets, "a", "b", "Budget", budget());
  expect(() => rewriteMovedFormulaNames("=Rate+Tax", scope,
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 1})), registry)).toThrow(/maxExpressionSteps/);
});
