import {captureEvaluationClock} from "@msheet/core/temporal";
import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import type { WorkbookCommand } from "../commands";
import { createFormulaEnvironment } from "../formula-environment";
import { prepareTablePivotSource } from "../features/table-pivot-source";
import { CommandCoordinator } from "../internal/command-coordinator";
import { ownData, type Immutable } from "../internal/owned-data";
import { createCommandBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { WorkbookState } from "../model/workbook";
import { prepareCalculatedState } from "../prepare-calculated-state";
import { prepareWorkbookCommand } from "../prepare-command";
import { prepareWorkbookCandidate } from "../prepare-workbook-candidate";

// Exercise the real publication/finalization lifecycle with only the source
// portion of conversion. Formula/style/filter/object conversion is not modeled
// by this fixture and still needs full command orchestration.
function coordinator(initial: Immutable<WorkbookState>) {
  const registry = createFormulaEnvironment([]), limits = resolveCalculationLimits(), now = new Date(0);
  return new CommandCoordinator<WorkbookState, WorkbookCommand | {kind: "fixture.convert"}>(initial, (base, command) => {
    const budget = createCommandBudget(limits);
    if (command.kind !== "fixture.convert") return prepareWorkbookCommand(base, command, registry, limits, captureEvaluationClock(now), budget);
    const table = base.state.document.tables["table-1"], sheet = base.state.document.sheets[table.sheetId];
    const sources = Object.fromEntries(Object.entries(base.state.document.pivotSources).map(([id, source]) =>
      [id, prepareTablePivotSource(source, table, {rows: sheet.gridRows, cols: sheet.gridCols}, budget)]));
    const tables = {...base.state.document.tables}; delete tables[table.id];
    const candidate = ownData({...base.state, document: {...base.state.document, tables, pivotSources: sources}});
    const calculated = prepareCalculatedState(candidate, {}, registry, limits, budget, true, {includeVolatile: false});
    return calculated.status !== "prepared" ? calculated : prepareWorkbookCandidate(base.state, ownData(calculated.state), registry, limits, budget);
  }, () => {});
}

async function fixture(policy: "manual" | "onSourceChange", input = "9") {
  const runtime = new WorkbookRuntime({}, () => {});
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "5"}]},
    {kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 1, col: 0}},
    {kind: "sheet.create", name: "Report"},
    {kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0}, source: {kind: "table", tableId: "table-1", refreshPolicy: policy},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "column_1", caption: "Sum", summarizeBy: "sum"}]}},
  ]})).toMatchObject({status: "committed"});
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input}]})).toMatchObject({status: "committed"});
  return runtime.read().state;
}

it.each(["manual", "onSourceChange"] as const)("preserves %s refresh policy through one reversible ownership transition", async policy => {
  const before = await fixture(policy), runtime = coordinator(before), oldResult = before.calculation.pivots["pivot-1"];
  let publications = 0; runtime.subscribe(() => publications++);
  const converted = await runtime.execute({kind: "fixture.convert"});
  expect(converted.status).toBe("committed"); if (converted.status !== "committed") return;
  const after = runtime.read().state, result = after.calculation.pivots["pivot-1"];
  expect(publications).toBe(1);
  expect(after.document.tables["table-1"]).toBeUndefined();
  expect(after.document.pivotSources["pivot-source-1"]).toMatchObject({kind: "region", refreshPolicy: policy,
    revision: before.document.pivotSources["pivot-source-1"].revision + 1});
  if (policy === "manual") {
    expect(result).toBe(oldResult);
    expect(result.sourceSnapshot.source.kind).toBe("table"); // Historical provenance, not live ownership.
    expect(result.sourceRevision).toBeLessThan(after.document.pivotSources["pivot-source-1"].revision);
  } else {
    expect(result.sourceSnapshot.source.kind).toBe("region");
    expect(result.sourceRevision).toBe(after.document.pivotSources["pivot-source-1"].revision);
    expect(result.sourceSnapshot.records).toEqual(oldResult.sourceSnapshot.records);
  }
  await runtime.restore(converted.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(converted.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("preserves a manual capture across error-valued edits until explicit refresh, including after repair", async () => {
  const before = await fixture("manual", "=1/0"), runtime = coordinator(before), cached = before.calculation.pivots["pivot-1"];
  expect(await runtime.execute({kind: "fixture.convert"})).toMatchObject({status: "committed"});
  const converted = runtime.read().state;
  expect(converted.calculation.pivots["pivot-1"]).toBe(cached);
  expect(await runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]})).toMatchObject({status: "committed"});
  const refreshed = runtime.read().state.calculation.pivots["pivot-1"];
  expect(refreshed.sourceSnapshot).toMatchObject({source: {kind: "region"}, records: [{column_1: {kind: "error", type: "#DIV/0!"}}]});
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "12"}]})).toMatchObject({status: "committed"});
  expect(runtime.read().state.calculation.pivots["pivot-1"]).toBe(refreshed);
  expect(await runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]})).toMatchObject({status: "committed"});
  expect(runtime.read().state.calculation.pivots["pivot-1"].sourceSnapshot).toMatchObject({source: {kind: "region"}, records: [{column_1: {value: 12}}]});
});

it("discards migration and table removal when final source revision allocation fails", async () => {
  const initial = await fixture("manual"), source = initial.document.pivotSources["pivot-source-1"];
  const before = ownData({...initial, document: {...initial.document,
    pivotSources: {...initial.document.pivotSources, [source.id]: {...source, revision: Number.MAX_SAFE_INTEGER}}}});
  const runtime = coordinator(before);
  let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "fixture.convert"})).toMatchObject({status: "rejected", code: "pivotSourceRevisionLimit"});
  expect(publications).toBe(0); expect(runtime.read().state).toBe(before);
});
