import { expect, it } from "vitest";
import { rewriteFormulaOwnerNames } from "@msheet/formula-language";
import { AxisSplice } from "../internal/axis-splice";
import { copySheetPivotFormulaProgram } from "../features/sheet-copy-pivot-formula";
import { createPivotFormulaProgram, extendPivotFormulaProgram, movePivotFormulaProgram, getPivotFormulaProgramPlacement,
  readPivotFormulaProgram, readPivotThresholdFormulaProgram } from "../features/pivot-formula-program";
import { decodeDocumentPivotFormulaProgram } from "../features/document-pivot-formula-program";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const source = {id: "s", name: "Source"}, target = {id: "copy", name: "Copied"}, external = {id: "external", name: "External"};
const owners = {source, target, tables: [{from: "Sales", to: "Sales_Copy"}], pivotIds: {}};

it("copies moved report programs and thresholds through structural history and serialization", () => {
  let program = createPivotFormulaProgram({formula: "=Source!A6+External!$B$2+SUM(Sales[Amount])", formulaAnchor: {row: 5, col: 0}, reportAnchor: {row: 4, col: 0}, host: external}, budget());
  program = movePivotFormulaProgram(program, {host: source, anchor: {row: 8, col: 2}}, budget());
  program = extendPivotFormulaProgram(program, source, "row", new AxisSplice("delete", 30, 3, 2), budget());
  const copied = copySheetPivotFormulaProgram(program, owners, budget());
  const rewrite = (formula: string) => rewriteFormulaOwnerNames(formula, {sheets: [{from: source.name, to: target.name}], tables: owners.tables});
  for (const offset of [{row: 0, col: 0}, {row: 10, col: 1}, {row: 100000, col: 2}]) {
    const original = readPivotFormulaProgram(program, offset, budget());
    expect(readPivotFormulaProgram(copied, offset, budget())).toEqual({...original, formula: rewrite(original.formula)});
  }
  const threshold = readPivotThresholdFormulaProgram(program, budget());
  expect(readPivotThresholdFormulaProgram(copied, budget())).toEqual({...threshold, formula: rewrite(threshold.formula)});
  const placement = getPivotFormulaProgramPlacement(copied, budget());
  expect(placement.host).toEqual(target);
  expect(getPivotFormulaProgramPlacement(program, budget()).host).toEqual(source);
  expect(decodeDocumentPivotFormulaProgram(JSON.parse(JSON.stringify(copied)), {sheetId: target.id, sheetName: target.name, anchor: placement.anchor}, budget())).toEqual(copied);
  const moved = extendPivotFormulaProgram(copied, target, "row", new AxisSplice("insert", 28, 0, 2), budget());
  expect(getPivotFormulaProgramPlacement(moved, budget()).anchor.row).toBe(placement.anchor.row + 2);
  expect(Object.isFrozen(copied.transforms)).toBe(true);
});
