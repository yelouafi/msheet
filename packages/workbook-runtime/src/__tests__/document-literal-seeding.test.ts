import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {planDocumentFormulaCalculation} from "../prepare-document-formula-calculation";
import {createFormulaEnvironment} from "../formula-environment";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {exportWorkbookDocument} from "../export-workbook-document";
import {ownData} from "../internal/owned-data";
import {CellEditor} from "../internal/cell-store";
import type {CalculatedCell} from "../model/workbook";
const sheetId = "sheet-1", limits = resolveCalculationLimits(), registry = createFormulaEnvironment([]);

it("reconstructs literals and their dependents from captured authored data across yields", async () => {
  const runtime = new WorkbookRuntime({rows: 400, cols: 3}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    ...Array.from({length: 300}, (_, row) => ({row, col: 0, input: String(row + 1)})),
    {row: 0, col: 1, input: "=A300+1"}, {row: 1, col: 1, input: "=A1+A2"},
    {row: 301, col: 0, input: "FALSE"}, {row: 302, col: 0, input: "text"},
  ]});
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 350, col: 0, format: {bold: true}}]});
  const before = runtime.read().state, expected = runtime.snapshot().document();
  // Reconstruction must not derive literals from saved caches. Agreement with
  // those caches remains a separate validator, exercised by document replay tests.
  const corrupt = new CellEditor<CalculatedCell>(before.calculation.cells[sheetId]);
  corrupt.set(299, 0, {value: {kind: "number", value: 999}}); corrupt.delete(0, 0);
  const candidate = ownData({...before, calculation: {...before.calculation, cells: {[sheetId]: corrupt.finish().cells}}});
  const plan = planDocumentFormulaCalculation(candidate, registry, limits, createCalculationBudget(limits), candidate.calculation.formulaEvaluations);
  let step = plan.next(), pauses = 0;
  expect(step.done).toBe(false);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 299, col: 0, input: "1000"}]});
  runtime.dispose();
  while (!step.done) {pauses++; expect(step.value).toBeUndefined(); step = plan.next();}
  expect(pauses).toBeGreaterThan(1);
  if (step.value.status !== "prepared") throw Error(`Unexpected ${step.value.status}`);
  expect(exportWorkbookDocument(step.value.state, createCalculationBudget(limits))).toEqual(expected);
});

it("keeps source state intact on interrupted or budget-exhausted initialization", async () => {
  const runtime = new WorkbookRuntime({rows: 400, cols: 1}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: Array.from({length: 300}, (_, row) => ({row, col: 0, input: "literal"}))});
  const before = runtime.read().state;
  const canceled = planDocumentFormulaCalculation(before, registry, limits, createCalculationBudget(limits));
  expect(canceled.next().done).toBe(false); canceled.return(undefined as never);
  expect(canceled.next().done).toBe(true);
  const bounded = resolveCalculationLimits({maxCellReads: 128});
  const plan = planDocumentFormulaCalculation(before, registry, bounded, createCalculationBudget(bounded));
  expect(plan.next().done).toBe(false);
  expect(() => plan.next()).toThrow("maxCellReads");
  expect(runtime.read().state).toBe(before);
  runtime.dispose();
});
