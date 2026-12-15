import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {planDocumentFormulaCalculation} from "../prepare-document-formula-calculation";
import {createFormulaEnvironment} from "../formula-environment";
import {createCommandBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {exportWorkbookDocument} from "../export-workbook-document";
import {ownData} from "../internal/owned-data";
import {CellEditor} from "../internal/cell-store";
import {CellStoreBuilder} from "../internal/cell-store-builder";
import type {CellBlockCodec} from "../internal/cell-store-codec";
import type {AuthoredCell} from "../model/workbook";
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
  const plan = planDocumentFormulaCalculation(candidate, registry, limits, createCommandBudget(limits), candidate.calculation.formulaEvaluations);
  let step = plan.next(), pauses = 0;
  expect(step.done).toBe(false);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 299, col: 0, input: "1000"}]});
  runtime.dispose();
  while (!step.done) {pauses++; expect(step.value).toBeUndefined(); step = plan.next();}
  expect(pauses).toBeGreaterThan(1);
  if (step.value.status !== "prepared") throw Error(`Unexpected ${step.value.status}`);
  expect(exportWorkbookDocument(step.value.state, createCommandBudget(limits))).toEqual(expected);
});

it("keeps source state intact on interrupted or budget-exhausted initialization", async () => {
  const runtime = new WorkbookRuntime({rows: 400, cols: 1}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: Array.from({length: 300}, (_, row) => ({row, col: 0, input: "literal"}))});
  const before = runtime.read().state;
  const canceled = planDocumentFormulaCalculation(before, registry, limits, createCommandBudget(limits));
  expect(canceled.next().done).toBe(false); canceled.return(undefined as never);
  expect(canceled.next().done).toBe(true);
  const bounded = resolveCalculationLimits({maxCellReads: 128});
  const plan = planDocumentFormulaCalculation(before, registry, bounded, createCommandBudget(bounded));
  expect(plan.next().done).toBe(false);
  expect(() => plan.next()).toThrow("maxCellReads");
  expect(runtime.read().state).toBe(before);
  runtime.dispose();
});


it("replays distant formulas across long literal runs without changing initial scan charges", async () => {
  const runtime = new WorkbookRuntime({rows: 4097, cols: 2}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    ...Array.from({length: 4097}, (_, row) => ({row, col: 0, input: String(row + 1)})),
    {row: 0, col: 1, input: "=A4097+1"}, {row: 4096, col: 1, input: "=B1+A1"},
  ]});
  const captured = runtime.read().state, expected = runtime.snapshot().document(), budget = createCommandBudget(limits);
  const plan = planDocumentFormulaCalculation(captured, registry, limits, budget, captured.calculation.formulaEvaluations);
  let step = plan.next();
  expect(step.done).toBe(false);
  expect(budget.remaining("maxCellReads")).toBe(limits.maxCellReads - 128);
  expect(budget.remaining("maxMaterializedCells")).toBe(limits.maxMaterializedCells - 128);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 4096, col: 0, input: "9000"}]});
  let checkpoints = 1;
  while (!step.done) {step = plan.next(); if (!step.done) checkpoints++;}
  expect(checkpoints).toBeGreaterThan(32);
  if (step.value.status !== "prepared") throw Error(`Unexpected ${step.value.status}`);
  expect(exportWorkbookDocument(step.value.state, createCommandBudget(limits))).toEqual(expected);
  expect(runtime.snapshot().cell(sheetId, {row: 4096, col: 1})?.value).toEqual({kind: "number", value: 9002});
  const canceled = planDocumentFormulaCalculation(captured, registry, limits, createCommandBudget(limits));
  expect(canceled.next().done).toBe(false); canceled.return(undefined as never);
  expect(canceled.next().done).toBe(true);
  expect(runtime.read().state).not.toBe(captured);
  runtime.dispose();
});

it("preserves null-literal cache checks at the exact cooperative scan budget boundary", async () => {
  const runtime = new WorkbookRuntime({rows: 128, cols: 1}, () => {});
  await runtime.execute({kind: "cells.format", sheetId, writes: Array.from({length: 128}, (_, row) => ({row, col: 0, format: {bold: true}}))});
  const captured = runtime.read().state, bounded = resolveCalculationLimits({maxCellReads: 255, maxMaterializedCells: 128});
  const budget = createCommandBudget(bounded), plan = planDocumentFormulaCalculation(captured, registry, bounded, budget);
  expect(plan.next().done).toBe(false);
  expect(budget.remaining("maxCellReads")).toBe(0); expect(budget.remaining("maxMaterializedCells")).toBe(0);
  expect(() => plan.next()).toThrow("maxCellReads");
  const short = resolveCalculationLimits({maxCellReads: 254});
  const rejected = planDocumentFormulaCalculation(captured, registry, short, createCommandBudget(short));
  expect(() => rejected.next()).toThrow("maxCellReads");
  expect(runtime.read().state).toBe(captured); runtime.dispose();
});

it("reads only formulas during replay and can cancel inside compilation after a long literal scan", () => {
  const runtime = new WorkbookRuntime({rows: 4096, cols: 2}, () => {}), base = runtime.read().state;
  let reads = 0, rejectLiteralReads = false;
  const codec: CellBlockCodec<AuthoredCell> = {equals: Object.is, pack: values => ({read: index => {
    const value = values[index]; reads++;
    if (rejectLiteralReads && value.content.kind === "literal") throw Error("Replay scanned a literal.");
    return value;
  }})};
  const builder = new CellStoreBuilder(codec);
  for (let row = 0; row < 4096; row++) builder.add(row, 0, {content: {kind: "literal", input: "1", value: {kind: "number", value: 1}}});
  for (let row = 0; row < 130; row++) builder.add(row, 1, {content: {kind: "formula", formula: "=2"}});
  const finish = builder.planFinish(); let sealed = finish.next(); while (!sealed.done) sealed = finish.next();
  const captured = ownData({...base, document: {...base.document, sheets: {[sheetId]: {...base.document.sheets[sheetId], cells: sealed.value}}}});
  const plan = planDocumentFormulaCalculation(captured, registry, limits, createCommandBudget(limits));
  try {
    let step = plan.next();
    while (!step.done && reads < 4226) step = plan.next();
    expect(step.done).toBe(false); expect(reads).toBe(4226);
    rejectLiteralReads = true;
    while (!step.done && reads < 4354) step = plan.next();
    expect(step.done).toBe(false); expect(reads).toBe(4354);
    plan.return(undefined as never); expect(plan.next().done).toBe(true);
    expect(runtime.read().state).toBe(base);
    reads = 0; rejectLiteralReads = false;
    const complete = planDocumentFormulaCalculation(captured, registry, limits, createCommandBudget(limits));
    let completed = complete.next();
    while (!completed.done && reads < 4226) completed = complete.next();
    expect(reads).toBe(4226); rejectLiteralReads = true;
    while (!completed.done) completed = complete.next();
    if (completed.value.status !== "prepared") throw Error(`Unexpected ${completed.value.status}`);
    rejectLiteralReads = false;
    const document = exportWorkbookDocument(completed.value.state, createCommandBudget(limits));
    expect(document.sheets[sheetId].cells).toHaveLength(4226);
    expect(document.results.cells[sheetId]).toHaveLength(4226);
    expect(document.results.cells[sheetId].filter(cell => cell.col === 1).sort((a, b) => a.row - b.row)).toEqual(
      Array.from({length: 130}, (_, row) => ({row, col: 1, data: {value: {kind: "number", value: 2}}})));
  } finally {plan.return(undefined as never); runtime.dispose();}
});
