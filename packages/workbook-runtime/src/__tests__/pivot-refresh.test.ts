import { getNamedRangeStorageKey } from "@msheet/core/named-ranges";
import { prepareStructuralNameBindings } from "../features/structural-name-bindings";
import { createNameFormulaReader } from "../features/name-formula-reader";
import { decodeDocumentNameBindings } from "../features/document-name-bindings";
import { AxisSplice } from "../internal/axis-splice";
import { preparePivotMovement } from "../prepare-pivot-movement";
import { expect, it } from "vitest";
import { normalizePivotDefinition, synchronousPivotComputationExecutor } from "@msheet/pivot";
import { FORMULA_FUNCTION_PACK as reference } from "@msheet/formula-pack-reference";
import { FORMULA_FUNCTION_PACK as logical } from "@msheet/formula-pack-logical";
import type { WorkbookCommand } from "../commands";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { preparePivotSource } from "../features/pivot-source";
import { preparePivotCalculation } from "../features/pivot-calculation";
import { preparePivotRefresh, preparePivotRefreshAttempts, preparePivotRefreshFromAttempts } from "../prepare-pivot-refresh";
import { preparePivotRefreshInstallation } from "../prepare-pivot-installation";
import { prepareSettledPivotRefresh, planSettledPivotRefresh } from "../prepare-settled-pivot-refresh";
import { startPivotCalculationPlan } from "../internal/pivot-calculation-plan";
import { prepareWorkbookCandidate, planWorkbookCandidate } from "../prepare-workbook-candidate";
import { prepareWorkbookCommand } from "../prepare-command";
import { createFormulaEnvironment } from "../formula-environment";
import { CommandCoordinator } from "../internal/command-coordinator";
import { readStoredCell } from "../internal/cell-store";
import { createCommandBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { storeDomainData } from "../model/domain-data";
import { ownData } from "../internal/owned-data";
import type { PivotSource, WorkbookState, CalculatedCell } from "../model/workbook";
import type { Immutable } from "../internal/owned-data";

const budget = () => createCommandBudget(resolveCalculationLimits());
const measure = (id: string) => ({id, sourceFieldId: "amount", caption: id, summarizeBy: "sum" as const});
const narrow = storeDomainData(normalizePivotDefinition({rowFieldIds: [], columnFieldIds: [], filters: [], measures: [measure("sum")]}));
const wide = storeDomainData(normalizePivotDefinition({rowFieldIds: ["group"], columnFieldIds: [], filters: [], measures: [measure("first"), measure("second"), measure("third")]}));

it("runs suspended refresh through the coordinator and publishes a formula chain once", async () => {
  const {edited, registry, limits} = await chained();
  const coordinator = new CommandCoordinator<WorkbookState, string>(edited, base => ({status: "pending",
    ...startPivotCalculationPlan(planSettledPivotRefresh(base.state, base.state, ["B", "A"], registry, limits, new Date(0), budget()), synchronousPivotComputationExecutor)}), () => {});
  const observations: unknown[] = [];
  coordinator.subscribe(commit => observations.push(commit.after.state.calculation.pivots.B.sourceSnapshot.records[0].amount));
  const refreshed = await coordinator.execute("refresh");
  expect(refreshed.status).toBe("committed");
  expect(observations).toEqual([{kind: "number", value: 11}]);
  expect(coordinator.read().state.calculation.pivots.A.resultRevision).toBe(edited.calculation.pivots.A.resultRevision + 1);
  if (refreshed.status !== "committed") return;
  const after = coordinator.read().state;
  await coordinator.restore(refreshed.commit.history, "undo");
  expect(coordinator.read().state).toBe(edited);
  await coordinator.restore(refreshed.commit.history, "redo");
  expect(coordinator.read().state).toBe(after);
});

it("preserves downstream repair, collision and cycle outcomes across suspension", async () => {
  const {edited, edit, registry, limits} = await chained();
  const repaired = edit(edited, [
    {row: 0, col: 2, input: '=IF(Report!E5>5,"Repaired",1/0)'},
    {row: 1, col: 2, input: "=IF(Report!E5>5,Report!E5,Report!E3)"},
  ]);
  const cycle = edit(edited, [{row: 1, col: 2, input: "=Report!E3"}]);
  const invalid = edit(edited, [{row: 0, col: 2, input: "=1/0"}]);
  const original = await fixture();
  const collision = ownData({...original, document: {...original.document, pivotTables: {...original.document.pivotTables,
    B: {...original.document.pivotTables.B, definition: wide}}}});
  for (const candidate of [repaired, cycle, invalid, collision, original]) {
    const expected = prepareSettledPivotRefresh(candidate, candidate, ["B", "A"], registry, limits, new Date(0), budget());
    const actual = await startPivotCalculationPlan(planSettledPivotRefresh(candidate, candidate, ["B", "A"], registry, limits, new Date(0), budget()), synchronousPivotComputationExecutor).result;
    expect(actual).toEqual(expected);
  }
});

it("stops suspended sibling calculations on cancellation", async () => {
  const candidate = await fixture(), registry = createFormulaEnvironment([]);
  let calls = 0, cancellations = 0;
  const task = startPivotCalculationPlan(planSettledPivotRefresh(candidate, candidate, ["A", "B"], registry, resolveCalculationLimits(), new Date(0), budget()), {
    execute() {calls++; return {result: new Promise(() => {}), cancel() {cancellations++;}};},
  });
  const rejected = expect(task.result).rejects.toThrow("cancelled");
  task.cancel(); await rejected;
  expect(calls).toBe(1); expect(cancellations).toBe(1);
  expect(candidate.calculation.pivots.A.resultRevision).toBe(4);
});

it("maps worker allocation exhaustion to terminal refresh rejection", async () => {
  const candidate = await fixture(), limits = resolveCalculationLimits({maxMaterializedCells: 6});
  const actual = await startPivotCalculationPlan(planSettledPivotRefresh(candidate, candidate, ["A", "B"], createFormulaEnvironment([]), limits,
    new Date(0), createCommandBudget(limits)), synchronousPivotComputationExecutor).result;
  expect(actual).toMatchObject({status: "rejected", code: "calculationLimit"});
});

it("settles automatic Pivot captures and final source revisions through the suspended candidate plan", async () => {
  const {state, edited, registry, limits} = await chained();
  const candidate = ownData({...edited, document: {...edited.document, pivotSources: Object.fromEntries(
    Object.entries(edited.document.pivotSources).map(([id, source]) => [id, {...source, refreshPolicy: "onSourceChange" as const}]))}});
  const expected = prepareWorkbookCandidate(state, candidate, registry, limits, new Date(0), budget());
  expect(expected.status).toBe("prepared");
  const actual = await startPivotCalculationPlan(planWorkbookCandidate(state, candidate, registry, limits, new Date(0), budget()), synchronousPivotComputationExecutor).result;
  expect(actual).toEqual(expected);
  if (actual.status !== "prepared") return;
  expect(actual.state.calculation.pivots.B.sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 11});
  expect(actual.state.calculation.pivots.A.sourceRevision).toBe(actual.state.document.pivotSources.source.revision);
  expect(actual.state.calculation.pivots.A.resultRevision).toBe(state.calculation.pivots.A.resultRevision + 1);
});

async function fixture() {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"},
    {row: 2, col: 0, input: "West"}, {row: 2, col: 1, input: "7"},
  ]});
  const state = runtime.read().state;
  const source: PivotSource = {id: "source", kind: "range", revision: 1, sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["group", "amount"], refreshPolicy: "manual"};
  const captured = preparePivotSource({source, sheet: state.document.sheets["sheet-1"], calculatedCells: state.calculation.cells["sheet-1"], budget: budget()});
  const result = (definition: typeof narrow, resultRevision: number) => ({...preparePivotCalculation({source: captured, definition, locale: state.document.settings.locale}), sourceRevision: 1, resultRevision});
  return ownData({...state, document: {...state.document, pivotSources: {source}, pivotTables: {
    A: {id: "A", name: "A", sourceId: "source", sheetId: "sheet-2", anchor: {row: 3, col: 1}, definition: wide},
    B: {id: "B", name: "B", sourceId: "source", sheetId: "sheet-2", anchor: {row: 1, col: 3}, definition: narrow},
  }}, calculation: {...state.calculation, pivots: {A: result(narrow, 4), B: result(wide, 9)}}});
}

it("validates simultaneous proposed extents rather than obsolete sibling extents", async () => {
  const candidate = await fixture();
  expect(preparePivotRefresh(candidate, ["A"], budget())).toMatchObject({status: "rejected", code: "pivotCollision"});
  const prepared = preparePivotRefresh(candidate, ["A", "B"], budget());
  expect(prepared.status).toBe("prepared");
  if (prepared.status !== "prepared") return;
  expect(prepared.results.A.layout.width).toBe(4);
  expect(prepared.results.B.layout.width).toBe(2);
  expect(prepared.results.A.sourceSnapshot).toBe(prepared.results.B.sourceSnapshot);
  expect(prepared.results.A).not.toHaveProperty("resultRevision");
  expect(candidate.calculation.pivots.A.resultRevision).toBe(4);
  expect(candidate.calculation.pivots.B.layout.width).toBe(4);
});

it("rejects colliding final proposals without exposing partially prepared results", async () => {
  const candidate = await fixture();
  const colliding = ownData({...candidate, document: {...candidate.document, pivotTables: {...candidate.document.pivotTables,
    B: {...candidate.document.pivotTables.B, definition: wide},
  }}});
  const rejected = preparePivotRefresh(colliding, ["A", "B"], budget());
  expect(rejected).toMatchObject({status: "rejected", code: "pivotCollision"});
  expect(rejected).not.toHaveProperty("results");
  expect(colliding.calculation).toBe(candidate.calculation);
});

it("proposes grid growth and keeps current dimensions and allocator state unchanged", async () => {
  const original = await fixture();
  const candidate = ownData({...original, document: {...original.document, pivotTables: {...original.document.pivotTables,
    A: {...original.document.pivotTables.A, anchor: {row: 8, col: 8}},
  }}});
  const prepared = preparePivotRefresh(candidate, ["A", "B"], budget());
  expect(prepared).toMatchObject({status: "prepared", grids: {"sheet-2": {rows: 12, cols: 12}}});
  expect(candidate.document.sheets["sheet-2"].gridRows).toBe(10);
  expect(candidate.identities).toBe(original.identities);
});

it("returns source/budget failures without consuming result revisions", async () => {
  const candidate = await fixture();
  expect(preparePivotRefresh(candidate, ["A", "missing"], budget())).toMatchObject({status: "rejected", code: "missingPivot"});
  expect(preparePivotRefresh(candidate, ["A", "B"], createCommandBudget(resolveCalculationLimits({maxMaterializedCells: 5}))))
    .toMatchObject({status: "rejected", code: "calculationLimit"});
  // Source capture fits exactly; aggregation must still share that budget.
  expect(preparePivotRefresh(candidate, ["A", "B"], createCommandBudget(resolveCalculationLimits({maxMaterializedCells: 6}))))
    .toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(candidate.calculation.pivots.A.resultRevision).toBe(4);
  expect(candidate.calculation.pivots.B.resultRevision).toBe(9);
});

function cellValue(state: Immutable<WorkbookState>, row: number, col: number) {
  const cell = readStoredCell<CalculatedCell>(state.calculation.cells["sheet-2"], row, col);
  return cell.present ? cell.value.value : null;
}

async function consumers(readPivot = false) {
  let calls = 0;
  const registry = createFormulaEnvironment([{functions: [{id: "counter", canonicalName: "COUNTER", category: "test", volatile: true,
    impl: (_args, context) => {
      if (readPivot) context.getCellValue("Report", 4, 4);
      return {kind: "number", value: ++calls};
    }}]}]);
  const candidate = await fixture();
  const seeded = prepareWorkbookCommand({revision: 0, state: candidate}, {kind: "cells.write", sheetId: "sheet-2", writes: [
    {row: 0, col: 9, input: "=E5"}, {row: 1, col: 9, input: "=COUNTER()"}, {row: 2, col: 9, input: "=J1*2"},
  ]}, registry);
  if (seeded.status !== "prepared") throw new Error("Expected consumer preparation");
  return {state: ownData(seeded.state), registry, calls: () => calls};
}

it("publishes results and dependent formulas together and restores them exactly", async () => {
  const {state, registry, calls} = await consumers();
  const limits = resolveCalculationLimits();
  const coordinator = new CommandCoordinator<WorkbookState, string>(state, base => {
    const allocation = budget();
    const proposal = preparePivotRefresh(base.state, ["A", "B"], allocation);
    return proposal.status === "rejected" ? proposal : preparePivotRefreshInstallation(base.state, base.state, proposal, registry, limits, new Date(0), allocation);
  }, () => {});
  const observations: unknown[] = [];
  coordinator.subscribe(commit => observations.push([commit.after.state.calculation.pivots.A.resultRevision, cellValue(commit.after.state, 0, 9), cellValue(commit.after.state, 2, 9)]));
  const refreshed = await coordinator.execute("refresh");
  expect(refreshed.status).toBe("committed");
  if (refreshed.status !== "committed") return;
  expect(observations).toEqual([[5, {kind: "number", value: 3}, {kind: "number", value: 6}]]);
  expect(calls()).toBe(1);
  const after = coordinator.read().state;
  expect(after.calculation.pivots.B.resultRevision).toBe(10);
  await coordinator.restore(refreshed.commit.history, "undo");
  expect(coordinator.read().state).toBe(state);
  await coordinator.restore(refreshed.commit.history, "redo");
  expect(coordinator.read().state).toBe(after);
  expect(calls()).toBe(1);
});

// Command-level resource: the cumulative maxMaterializedCells of Pivot installation and result projection (not formula work).
it("discards installed results when installation exhausts the command materialization budget", async () => {
  const {state, registry} = await consumers();
  const limits = resolveCalculationLimits({maxMaterializedCells: 1});
  const coordinator = new CommandCoordinator<WorkbookState, string>(state, base => {
    const proposal = preparePivotRefresh(base.state, ["A", "B"], budget());
    return proposal.status === "rejected" ? proposal : preparePivotRefreshInstallation(base.state, base.state, proposal, registry, limits, new Date(0), createCommandBudget(limits));
  }, () => {});
  let notifications = 0;
  coordinator.subscribe(() => notifications++);
  expect(await coordinator.execute("refresh")).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(coordinator.read().state).toBe(state);
  expect(coordinator.read().revision).toBe(0);
  expect(notifications).toBe(0);
});

it("still recalculates volatile formulas whose generated dependencies changed", async () => {
  const {state, registry, calls} = await consumers(true);
  const proposal = preparePivotRefresh(state, ["A", "B"], budget());
  if (proposal.status !== "prepared") throw new Error("Expected proposal");
  const installed = preparePivotRefreshInstallation(state, state, proposal, registry, resolveCalculationLimits(), new Date(0), budget());
  expect(installed.status).toBe("prepared");
  expect(calls()).toBe(2);
});

it("rejects stale or copied proposals and advances revisions once across provisional passes", async () => {
  const candidate = await fixture(), registry = createFormulaEnvironment([]), limits = resolveCalculationLimits();
  const proposal = preparePivotRefresh(candidate, ["A", "B"], budget());
  if (proposal.status !== "prepared") throw new Error("Expected refresh proposal");
  expect(preparePivotRefreshInstallation(candidate, candidate, {...proposal}, registry, limits, new Date(0), budget())).toMatchObject({code: "stalePivotRefresh"});
  const first = preparePivotRefreshInstallation(candidate, candidate, proposal, registry, limits, new Date(0), budget());
  if (first.status !== "prepared") throw new Error("Expected installation");
  const next = ownData(first.state);
  expect(preparePivotRefreshInstallation(candidate, next, proposal, registry, limits, new Date(0), budget())).toMatchObject({code: "stalePivotRefresh"});
  const secondProposal = preparePivotRefresh(next, ["A", "B"], budget());
  if (secondProposal.status !== "prepared") throw new Error("Expected second proposal");
  const second = preparePivotRefreshInstallation(candidate, next, secondProposal, registry, limits, new Date(0), budget());
  if (second.status !== "prepared") throw new Error("Expected second installation");
  expect(second.state.calculation.pivots.A.resultRevision).toBe(5);
  expect(second.state.calculation.pivots.B.resultRevision).toBe(10);
});

async function chained() {
  const registry = createFormulaEnvironment([reference, logical]), limits = resolveCalculationLimits();
  const initial = await fixture();
  const prime = prepareSettledPivotRefresh(initial, initial, ["A", "B"], registry, limits, new Date(0), budget());
  if (prime.status !== "prepared") throw new Error("Expected initial refresh");
  const edit = (state: Immutable<WorkbookState>, writes: {row: number; col: number; input: string}[]) => {
    const prepared = prepareWorkbookCommand({revision: 0, state}, {kind: "cells.write", sheetId: "sheet-1", writes}, registry);
    if (prepared.status !== "prepared") throw new Error("Expected source edit");
    return ownData(prepared.state);
  };
  const withFormula = edit(ownData(prime.state), [{row: 0, col: 2, input: "Dependent"}, {row: 1, col: 2, input: "=Report!E5"}]);
  const candidate = ownData({...withFormula, document: {...withFormula.document,
    pivotSources: {...withFormula.document.pivotSources, dependent: {id: "dependent", kind: "range" as const, revision: 1, sheetId: "sheet-1",
      range: {start: {row: 0, col: 2}, end: {row: 1, col: 2}}, fieldIds: ["amount"], refreshPolicy: "manual" as const}},
    pivotTables: {...withFormula.document.pivotTables, B: {...withFormula.document.pivotTables.B, sourceId: "dependent"}},
  }});
  const seeded = prepareSettledPivotRefresh(candidate, candidate, ["B"], registry, limits, new Date(0), budget());
  if (seeded.status !== "prepared") throw new Error("Expected dependent refresh");
  const state = ownData(seeded.state);
  return {state, edited: edit(state, [{row: 1, col: 1, input: "11"}]), edit, registry, limits};
}

it("settles a Pivot/formula/Pivot chain before its single publication", async () => {
  const {edited, registry, limits} = await chained();
  const coordinator = new CommandCoordinator<WorkbookState, string>(edited, base =>
    prepareSettledPivotRefresh(base.state, base.state, ["B", "A"], registry, limits, new Date(0), budget()), () => {});
  const observations: unknown[] = [];
  coordinator.subscribe(commit => {
    observations.push(commit.after.state.calculation.pivots.B.sourceSnapshot.records[0].amount);
  });
  expect(await coordinator.execute("refresh")).toMatchObject({status: "committed"});
  expect(observations).toEqual([{kind: "number", value: 11}]);
  const final = coordinator.read().state;
  expect(final.calculation.pivots.A.resultRevision).toBe(edited.calculation.pivots.A.resultRevision + 1);
  expect(final.calculation.pivots.B.resultRevision).toBe(edited.calculation.pivots.B.resultRevision + 1);
  expect(final.calculation.pivots.B.sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 11});
  expect(edited.calculation.pivots.B.sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 3});
});

it("rejects a fixed-value Pivot cycle rather than accepting matching source values", async () => {
  const {state, edit, registry, limits} = await chained();
  const candidate = edit(state, [{row: 1, col: 2, input: "=Report!E3"}]);
  expect(prepareSettledPivotRefresh(candidate, candidate, ["B"], registry, limits, new Date(0), budget()))
    .toMatchObject({status: "rejected", code: "pivotDependencyCycle"});
});

it("revalidates dynamically changed reads even when the captured values still match", async () => {
  const {edited, edit, registry, limits} = await chained();
  const candidate = edit(edited, [{row: 1, col: 2, input: '=INDIRECT(IF(Report!E5>5,"Report!E3","Report!E5"))'}]);
  expect(prepareSettledPivotRefresh(candidate, candidate, ["A", "B"], registry, limits, new Date(0), budget()))
    .toMatchObject({status: "rejected", code: "pivotDependencyCycle"});
});

it("lets upstream refresh repair a downstream header and dynamic cycle before publication", async () => {
  const {edited, edit, registry, limits} = await chained();
  const candidate = edit(edited, [
    {row: 0, col: 2, input: '=IF(Report!E5>5,"Repaired",1/0)'},
    {row: 1, col: 2, input: "=IF(Report!E5>5,Report!E5,Report!E3)"},
  ]);
  expect(preparePivotRefresh(candidate, ["A", "B"], budget())).toMatchObject({status: "rejected", code: "invalidHeader"});
  const coordinator = new CommandCoordinator<WorkbookState, string>(candidate, base =>
    prepareSettledPivotRefresh(base.state, base.state, ["B", "A"], registry, limits, new Date(0), budget()), () => {});
  const observations: unknown[] = [];
  coordinator.subscribe(commit => observations.push(commit.after.state.calculation.pivots.B.sourceSnapshot.records[0].amount));
  expect(await coordinator.execute("refresh")).toMatchObject({status: "committed"});
  expect(observations).toEqual([{kind: "number", value: 11}]);
  expect(coordinator.read().state.calculation.pivots.B.sourceSnapshot.fields[0].name).toBe("Repaired");
  expect(coordinator.read().state.calculation.pivots.A.resultRevision).toBe(candidate.calculation.pivots.A.resultRevision + 1);
});

it("discards ready upstream work when the downstream source remains invalid", async () => {
  const {edited, edit, registry, limits} = await chained();
  const candidate = edit(edited, [{row: 0, col: 2, input: "=1/0"}]);
  const coordinator = new CommandCoordinator<WorkbookState, string>(candidate, base =>
    prepareSettledPivotRefresh(base.state, base.state, ["A", "B"], registry, limits, new Date(0), budget()), () => {});
  let notifications = 0; coordinator.subscribe(() => notifications++);
  expect(await coordinator.execute("refresh")).toMatchObject({status: "rejected", code: "invalidHeader"});
  expect(coordinator.read().state).toBe(candidate);
  expect(notifications).toBe(0);
});

it("discards all passes on a late budget failure and bounds nonconverging refreshes", async () => {
  const {state, edited, edit, registry, limits} = await chained();
  const measured = budget();
  expect(prepareSettledPivotRefresh(edited, edited, ["A", "B"], registry, limits, new Date(0), measured).status).toBe("prepared");
  const used = limits.maxMaterializedCells - measured.remaining("maxMaterializedCells");
  const limited = resolveCalculationLimits({maxMaterializedCells: used - 1});
  const coordinator = new CommandCoordinator<WorkbookState, string>(edited, base =>
    prepareSettledPivotRefresh(base.state, base.state, ["A", "B"], registry, limited, new Date(0), createCommandBudget(limited)), () => {});
  let notifications = 0; coordinator.subscribe(() => notifications++);
  expect(await coordinator.execute("refresh")).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(coordinator.read().state).toBe(edited);
  expect(notifications).toBe(0);
  const cyclic = edit(state, [{row: 1, col: 2, input: "=Report!E3+1"}]);
  const cycleLimits = resolveCalculationLimits({maxMaterializedCells: 200});
  expect(prepareSettledPivotRefresh(cyclic, cyclic, ["B"], registry, cycleLimits, new Date(0), createCommandBudget(cycleLimits)))
    .toMatchObject({status: "rejected", code: "calculationLimit"});
});


it("reuses captured results for placement retries and rejects foreign or copied attempts", async () => {
  const candidate = await fixture(), allocation = budget();
  const attempts = preparePivotRefreshAttempts(candidate, ["A", "B"], allocation);
  if (attempts.status !== "captured") throw new Error("Expected computations");
  const remaining = allocation.remaining("maxMaterializedCells");
  expect(preparePivotRefreshFromAttempts(candidate, attempts, ["A"])).toMatchObject({status: "rejected", code: "pivotCollision"});
  const together = preparePivotRefreshFromAttempts(candidate, attempts, ["A", "B"]);
  expect(together.status).toBe("prepared");
  if (together.status === "prepared") expect(together.results.A).toBe(attempts.results.A);
  expect(allocation.remaining("maxMaterializedCells")).toBe(remaining);
  expect(preparePivotRefreshFromAttempts(candidate, {...attempts}, ["A", "B"]))
    .toMatchObject({status: "rejected", code: "stalePivotRefresh"});
  expect(preparePivotRefreshFromAttempts(ownData({...candidate}), attempts, ["A", "B"]))
    .toMatchObject({status: "rejected", code: "stalePivotRefresh"});
  expect(preparePivotRefreshFromAttempts(candidate, attempts, ["unknown"]))
    .toMatchObject({status: "rejected", code: "missingPivotComputation"});
});

it("refreshes successful siblings together when their new extent repairs an initially independent source", async () => {
  const original = await fixture(), registry = createFormulaEnvironment([logical]), limits = resolveCalculationLimits();
  const edited = prepareWorkbookCommand({revision: 0, state: original}, {kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 2, input: '=IF(Report!E6>0,"Repaired",1/0)'}, {row: 1, col: 2, input: "11"},
  ]}, registry);
  if (edited.status !== "prepared") throw new Error("Expected formula preparation");
  const candidate = ownData({...edited.state, document: {...edited.state.document,
    pivotSources: {...edited.state.document.pivotSources, dependent: {id: "dependent", kind: "range" as const, revision: 1,
      sheetId: "sheet-1", range: {start: {row: 0, col: 2}, end: {row: 1, col: 2}}, fieldIds: ["amount"], refreshPolicy: "manual" as const}},
    pivotTables: {...edited.state.document.pivotTables, C: {id: "C", name: "C", sourceId: "dependent", sheetId: "sheet-2",
      anchor: {row: 7, col: 0}, definition: narrow}},
  }});
  const attempts = preparePivotRefreshAttempts(candidate, ["C", "A", "B"], budget());
  expect(attempts).toMatchObject({status: "captured", failures: {C: {code: "invalidHeader"}}});
  if (attempts.status !== "captured") return;
  // B is above A on the report sheet; request order does not set refresh order.
  expect(Object.keys(attempts.results)).toEqual(["B", "A"]);
  const coordinator = new CommandCoordinator<WorkbookState, string>(candidate, base =>
    prepareSettledPivotRefresh(base.state, base.state, ["C", "A", "B"], registry, limits, new Date(0), budget()), () => {});
  let notifications = 0; coordinator.subscribe(() => notifications++);
  expect(await coordinator.execute("refresh")).toMatchObject({status: "committed"});
  expect(notifications).toBe(1);
  expect(coordinator.read().state.calculation.pivots.C.sourceSnapshot.fields[0].name).toBe("Repaired");
  expect(coordinator.read().state.calculation.pivots.C.sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 11});
  expect(coordinator.read().state.calculation.pivots.A.resultRevision).toBe(5);
  expect(candidate.calculation.pivots.C).toBeUndefined();
});


it("dispatches refresh as one reversible command and captures caller IDs before queuing", async () => {
  const {edited, registry, limits} = await chained();
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(edited,
    (base, command) => prepareWorkbookCommand(base, command, registry, limits, new Date(0)), () => {});
  const ids = ["B", "A", "B"];
  let notifications = 0; coordinator.subscribe(() => notifications++);
  const pending = coordinator.execute({kind: "pivot.refresh", pivotIds: ids});
  ids.splice(0, ids.length, "missing");
  const result = await pending;
  expect(result.status).toBe("committed");
  if (result.status !== "committed") return;
  const after = coordinator.read().state;
  expect(after.calculation.pivots.B.sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 11});
  expect(after.calculation.pivots.A.resultRevision).toBe(edited.calculation.pivots.A.resultRevision + 1);
  expect(notifications).toBe(1);
  expect(await coordinator.restore(result.commit.history, "undo")).toMatchObject({status: "committed"});
  expect(coordinator.read().state).toBe(edited);
  expect(await coordinator.restore(result.commit.history, "redo")).toMatchObject({status: "committed"});
  expect(coordinator.read().state).toBe(after);
});

it("keeps repeated batched refreshes on the original revision base and rolls back later rejection", async () => {
  const {state, registry, limits} = await chained();
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(state,
    (base, command) => prepareWorkbookCommand(base, command, registry, limits, new Date(0)), () => {});
  const commands: WorkbookCommand & {kind: "workbook.batch"} = {kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "11"}]},
    {kind: "pivot.refresh", pivotIds: ["A", "B"]},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "17"}]},
    {kind: "pivot.refresh", pivotIds: ["A", "B"]},
  ]};
  let notifications = 0; coordinator.subscribe(() => notifications++);
  expect(await coordinator.execute({...commands, commands: [...commands.commands, {kind: "pivot.refresh", pivotIds: ["missing"]}]}))
    .toMatchObject({status: "rejected", code: "missingPivot"});
  expect(coordinator.read().state).toBe(state);
  expect(notifications).toBe(0);
  expect(await coordinator.execute(commands)).toMatchObject({status: "committed"});
  expect(notifications).toBe(1);
  const final = coordinator.read().state;
  expect(final.calculation.pivots.B.sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 17});
  for (const id of ["A", "B"]) expect(final.calculation.pivots[id].resultRevision).toBe(state.calculation.pivots[id].resultRevision + 1);
});

it("validates refresh descriptors without publication and preserves an empty refresh as unchanged", async () => {
  const state = await fixture(), registry = createFormulaEnvironment([]);
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(state,
    (base, command) => prepareWorkbookCommand(base, command, registry), () => {});
  let notifications = 0; coordinator.subscribe(() => notifications++);
  for (const pivotIds of [null, "A", [""], [1]]) {
    expect(await coordinator.execute({kind: "pivot.refresh", pivotIds} as unknown as WorkbookCommand))
      .toMatchObject({status: "rejected", code: "invalidPivotRefresh"});
  }
  expect(await coordinator.execute({kind: "pivot.refresh", pivotIds: []})).toMatchObject({status: "unchanged"});
  expect(await coordinator.execute({kind: "pivot.refresh", pivotIds: ["__proto__"]})).toMatchObject({status: "rejected", code: "missingPivot"});
  expect(coordinator.read().state).toBe(state);
  expect(notifications).toBe(0);
});


it("rejects refresh revision exhaustion atomically without poisoning the command queue", async () => {
  const {state, registry} = await consumers();
  const exhausted = ownData({...state, calculation: {...state.calculation, pivots: {...state.calculation.pivots,
    B: {...state.calculation.pivots.B, resultRevision: Number.MAX_SAFE_INTEGER},
  }}});
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(exhausted,
    (base, command) => prepareWorkbookCommand(base, command, registry), () => {});
  let notifications = 0; coordinator.subscribe(() => notifications++);
  expect(await coordinator.execute({kind: "pivot.refresh", pivotIds: ["A", "B"]}))
    .toMatchObject({status: "rejected", code: "pivotRevisionLimit"});
  expect(coordinator.read().state).toBe(exhausted);
  expect(notifications).toBe(0);
  expect(await coordinator.execute({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false}))
    .toMatchObject({status: "committed"});
  expect(notifications).toBe(1);
  expect(coordinator.read().state.calculation.pivots).toBe(exhausted.calculation.pivots);
});

async function automaticFixture(manualDependent = false) {
  const {state, registry, limits} = await chained();
  const configured = ownData({...state, document: {...state.document, pivotSources: {
    source: {...state.document.pivotSources.source, refreshPolicy: "onSourceChange" as const},
    dependent: {...state.document.pivotSources.dependent, refreshPolicy: manualDependent ? "manual" as const : "onSourceChange" as const},
  }}});
  const prepared = prepareWorkbookCommand({revision: 0, state: configured}, {kind: "pivot.refresh", pivotIds: ["A", "B"]}, registry, limits);
  if (prepared.status !== "prepared") throw new Error("Expected automatic fixture preparation");
  const initial = ownData(prepared.state);
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(initial,
    (base, command) => prepareWorkbookCommand(base, command, registry, limits, new Date(0)), () => {});
  return {initial, coordinator, registry, limits};
}

it("publishes a source edit and an automatic Pivot/formula/Pivot chain together", async () => {
  const {initial, coordinator} = await automaticFixture();
  const observations: unknown[] = [];
  coordinator.subscribe(commit => observations.push(commit.after.state.calculation.pivots.B.sourceSnapshot.records[0].amount));
  const result = await coordinator.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "19"}]});
  expect(result.status).toBe("committed");
  if (result.status !== "committed") return;
  expect(observations).toEqual([{kind: "number", value: 19}]);
  const final = coordinator.read().state;
  for (const id of ["A", "B"]) expect(final.calculation.pivots[id].resultRevision).toBe(initial.calculation.pivots[id].resultRevision + 1);
  await coordinator.restore(result.commit.history, "undo");
  expect(coordinator.read().state).toBe(initial);
  await coordinator.restore(result.commit.history, "redo");
  expect(coordinator.read().state).toBe(final);
});

it("retains manually refreshed results and skips unchanged automatic source captures", async () => {
  const {initial, coordinator} = await automaticFixture(true);
  expect(await coordinator.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 8, col: 8, input: "unrelated"}]}))
    .toMatchObject({status: "committed"});
  expect(coordinator.read().state.calculation.pivots).toBe(initial.calculation.pivots);
  expect(await coordinator.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "19"}]}))
    .toMatchObject({status: "committed"});
  expect(coordinator.read().state.calculation.pivots.A.resultRevision).toBe(initial.calculation.pivots.A.resultRevision + 1);
  expect(coordinator.read().state.calculation.pivots.B).toBe(initial.calculation.pivots.B);
});

it("settles automatic sources at the batch boundary and discards invalid final sources", async () => {
  const {initial, coordinator} = await automaticFixture();
  let notifications = 0; coordinator.subscribe(() => notifications++);
  const invalid = {kind: "cells.write" as const, sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1/0"}]};
  expect(await coordinator.execute(invalid)).toMatchObject({status: "rejected", code: "invalidHeader"});
  expect(coordinator.read().state).toBe(initial);
  expect(notifications).toBe(0);
  expect(await coordinator.execute({kind: "workbook.batch", commands: [invalid,
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Group"}, {row: 1, col: 1, input: "23"}]},
  ]})).toMatchObject({status: "committed"});
  expect(notifications).toBe(1);
  expect(coordinator.read().state.calculation.pivots.B.sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 23});
});

it("rejects a new automatic dependency cycle even when source values remain identical", async () => {
  const {initial, coordinator} = await automaticFixture();
  let notifications = 0; coordinator.subscribe(() => notifications++);
  expect(await coordinator.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 2, input: "=Report!E3"}]}))
    .toMatchObject({status: "rejected", code: "pivotDependencyCycle"});
  expect(coordinator.read().state).toBe(initial);
  expect(notifications).toBe(0);
});

it("rolls back the authored edit when automatic refresh exhausts the shared command budget", async () => {
  const {initial, registry, limits} = await automaticFixture();
  const command: WorkbookCommand = {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "31"}]};
  const measured = createCommandBudget(limits);
  expect(prepareWorkbookCommand({revision: 0, state: initial}, command, registry, limits, new Date(0), measured).status).toBe("prepared");
  const used = limits.maxMaterializedCells - measured.remaining("maxMaterializedCells");
  const restricted = resolveCalculationLimits({maxMaterializedCells: used - 1});
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(initial,
    (base, descriptor) => prepareWorkbookCommand(base, descriptor, registry, restricted, new Date(0)), () => {});
  let notifications = 0; coordinator.subscribe(() => notifications++);
  expect(await coordinator.execute(command)).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(coordinator.read().state).toBe(initial);
  expect(notifications).toBe(0);
});

it("tracks current manual source revisions independently of historical Pivot captures", async () => {
  const {state, registry, limits} = await chained();
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(state,
    (base, command) => prepareWorkbookCommand(base, command, registry, limits), () => {});
  const write = (input: string): Extract<WorkbookCommand, {kind: "cells.write"}> => ({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]});
  const revision = state.document.pivotSources.source.revision;
  const result = await coordinator.execute(write("=1/0"));
  expect(result.status).toBe("committed");
  if (result.status !== "committed") return;
  expect(coordinator.read().state.document.pivotSources.source.revision).toBe(revision + 1);
  expect(coordinator.read().state.calculation.pivots.A).toBe(state.calculation.pivots.A);
  expect(await coordinator.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 9, col: 9, input: "outside"}]}))
    .toMatchObject({status: "committed"});
  expect(coordinator.read().state.document.pivotSources.source.revision).toBe(revision + 1);
  expect(await coordinator.execute(write("Group"))).toMatchObject({status: "committed"});
  expect(coordinator.read().state.document.pivotSources.source.revision).toBe(revision + 2);
  expect(coordinator.read().state.calculation.pivots.A.sourceRevision).toBe(state.calculation.pivots.A.sourceRevision);
  const beforeBatch = coordinator.read().state;
  expect(await coordinator.execute({kind: "workbook.batch", commands: [write("Temporary"), write("Group")]}))
    .toMatchObject({status: "committed"});
  expect(coordinator.read().state.document.pivotSources.source.revision).toBe(beforeBatch.document.pivotSources.source.revision);
});

it("stamps automatic results and their source snapshots with the committed source revision", async () => {
  const {initial, coordinator} = await automaticFixture();
  expect(await coordinator.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "11"}]},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "29"}]},
  ]})).toMatchObject({status: "committed"});
  const final = coordinator.read().state;
  for (const [id, sourceId] of [["A", "source"], ["B", "dependent"]]) {
    expect(final.document.pivotSources[sourceId].revision).toBe(initial.document.pivotSources[sourceId].revision + 1);
    expect(final.calculation.pivots[id].sourceRevision).toBe(final.document.pivotSources[sourceId].revision);
    expect(final.calculation.pivots[id].sourceSnapshot.source.revision).toBe(final.document.pivotSources[sourceId].revision);
  }
  expect(await coordinator.execute({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false})).toMatchObject({status: "committed"});
  expect(coordinator.read().state.calculation.pivots).toBe(final.calculation.pivots);
});

it("settles explicitly refreshed manual results against the batch's final source", async () => {
  const {state, registry, limits} = await chained();
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(state,
    (base, command) => prepareWorkbookCommand(base, command, registry, limits), () => {});
  expect(await coordinator.execute({kind: "workbook.batch", commands: [
    {kind: "pivot.refresh", pivotIds: ["A", "B"]},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "37"}]},
  ]})).toMatchObject({status: "committed"});
  const final = coordinator.read().state;
  expect(final.calculation.pivots.B.sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 37});
  expect(final.calculation.pivots.A.resultRevision).toBe(state.calculation.pivots.A.resultRevision + 1);
  expect(final.calculation.pivots.A.sourceRevision).toBe(final.document.pivotSources.source.revision);
});

it("rejects source revision exhaustion without publishing the authored source edit", async () => {
  const {state, registry, limits} = await chained();
  const initial = ownData({...state, document: {...state.document, pivotSources: {...state.document.pivotSources,
    source: {...state.document.pivotSources.source, revision: Number.MAX_SAFE_INTEGER},
  }}});
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(initial,
    (base, command) => prepareWorkbookCommand(base, command, registry, limits), () => {});
  let notifications = 0; coordinator.subscribe(() => notifications++);
  expect(await coordinator.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "41"}]}))
    .toMatchObject({status: "rejected", code: "pivotSourceRevisionLimit"});
  expect(coordinator.read().state).toBe(initial);
  expect(notifications).toBe(0);
});

it("blocks deletion of a live Pivot source and removes report owners and generated results atomically", async () => {
  const {state, registry, limits} = await chained();
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(state,
    (base, command) => prepareWorkbookCommand(base, command, registry, limits), () => {});
  let notifications = 0; coordinator.subscribe(() => notifications++);
  expect(await coordinator.execute({kind: "sheet.delete", sheetId: "sheet-1"})).toMatchObject({status: "rejected", code: "pivotSourceInUse"});
  expect(coordinator.read().state).toBe(state); expect(notifications).toBe(0);
  const removed = await coordinator.execute({kind: "sheet.delete", sheetId: "sheet-2"});
  expect(removed.status).toBe("committed");
  if (removed.status !== "committed") return;
  expect(notifications).toBe(1);
  expect(coordinator.read().state.document.pivotTables).toEqual({});
  expect(coordinator.read().state.calculation.pivots).toEqual({});
  expect(coordinator.read().state.calculation.generated["sheet-2"]).toBeUndefined();
  await coordinator.restore(removed.commit.history, "undo");
  expect(coordinator.read().state).toBe(state);
});

it("refreshes surviving slicer-filtered Pivots during deletion or rolls back the whole deletion", async () => {
  const {state, registry, limits} = await chained();
  const created = prepareWorkbookCommand({revision: 0, state}, {kind: "sheet.create", name: "Controls"}, registry, limits);
  if (created.status !== "prepared") throw new Error("Expected controls sheet");
  const configured = ownData({...created.state, document: {...created.state.document,
    sheetObjects: {slicer: {id: "slicer", kind: "slicer" as const, name: "Slicer", sheetId: "sheet-3", zIndex: 0,
      anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 100, height: 100},
      slicer: {sourceId: "source", fieldId: "group", pivotTableIds: ["A"], presentation: "list" as const}}},
    pivotTables: {...created.state.document.pivotTables, A: {...created.state.document.pivotTables.A,
      definition: {...created.state.document.pivotTables.A.definition, filters: [{id: "filter", kind: "slicerItems" as const,
        slicerId: "slicer", fieldId: "group", mode: "include" as const, items: ["East"]}]} }},
  }});
  const seeded = prepareWorkbookCommand({revision: 0, state: configured}, {kind: "pivot.refresh", pivotIds: ["A"]}, registry, limits);
  if (seeded.status !== "prepared") throw new Error("Expected filtered Pivot");
  const initial = ownData(seeded.state);
  for (const fail of [true, false]) {
    const candidate = fail ? ownData({...initial, calculation: {...initial.calculation, pivots: {...initial.calculation.pivots,
      A: {...initial.calculation.pivots.A, resultRevision: Number.MAX_SAFE_INTEGER}}}}) : initial;
    const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(candidate,
      (base, command) => prepareWorkbookCommand(base, command, registry, limits), () => {});
    let notifications = 0; coordinator.subscribe(() => notifications++);
    const result = await coordinator.execute({kind: "sheet.delete", sheetId: "sheet-3"});
    if (fail) {
      expect(result).toMatchObject({status: "rejected", code: "pivotRevisionLimit"});
      expect(coordinator.read().state).toBe(candidate); expect(notifications).toBe(0);
    } else {
      expect(result.status).toBe("committed"); expect(notifications).toBe(1);
      expect(coordinator.read().state.document.sheetObjects.slicer).toBeUndefined();
      expect(coordinator.read().state.document.pivotTables.A.definition.filters).toEqual([]);
      expect(coordinator.read().state.calculation.pivots.A.resultRevision).toBe(initial.calculation.pivots.A.resultRevision + 1);
      expect(coordinator.read().state.calculation.pivots.A.result.rowTree.length).toBeGreaterThan(initial.calculation.pivots.A.result.rowTree.length);
    }
  }
});

it("edits sibling definitions together when their old extents block an individual edit", async () => {
  const original = await fixture(), registry = createFormulaEnvironment([]);
  const initial = ownData({...original, document: {...original.document, pivotTables: {
    A: {...original.document.pivotTables.A, definition: narrow}, B: {...original.document.pivotTables.B, definition: wide},
  }}});
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(initial,
    (base, command) => prepareWorkbookCommand(base, command, registry), () => {});
  let notifications = 0; coordinator.subscribe(() => notifications++);
  expect(await coordinator.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "A", definition: wide}]}))
    .toMatchObject({status: "rejected", code: "pivotCollision"});
  expect(coordinator.read().state).toBe(initial); expect(notifications).toBe(0);
  expect(await coordinator.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "A", definition: wide}, {pivotId: "B", definition: narrow}]}))
    .toMatchObject({status: "committed"});
  expect(notifications).toBe(1);
  expect(coordinator.read().state.calculation.pivots.A.layout.width).toBe(4);
  expect(coordinator.read().state.calculation.pivots.B.layout.width).toBe(2);
  expect(coordinator.read().state.calculation.pivots.A.resultRevision).toBe(5);
  expect(coordinator.read().state.calculation.pivots.B.resultRevision).toBe(10);
});

it.each(["movement", "refresh"] as const)("preserves named caller history through Pivot %s grid growth", async kind => {
  const original = await fixture();
  const name = ownData({name: "Relative", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 0, col: 0},
    scope: {kind: "workbook" as const}, refersTo: "=Sheet1!$B2"});
  const callers = Object.values(original.document.sheets);
  const formulaBindings = prepareStructuralNameBindings(name, callers, original.document.sheets["sheet-2"], "row",
    new AxisSplice("insert", 10, 5, 1), budget());
  const key = getNamedRangeStorageKey(name.name, name.scope);
  const candidate = ownData({...original, document: {...original.document,
    namedRanges: {...original.document.namedRanges, [key]: {...name, formulaBindings}}}});
  const limits = resolveCalculationLimits(), registry = createFormulaEnvironment([]);
  let prepared;
  if (kind === "movement") {
    prepared = preparePivotMovement(candidate, {kind: "pivot.setPlacements", updates: [
      {pivotId: "A", sheetId: "sheet-2", anchor: {row: 9, col: 9}},
    ]}, registry, limits, new Date(0), budget());
  } else {
    const relocated = ownData({...candidate, document: {...candidate.document, pivotTables: {...candidate.document.pivotTables,
      A: {...candidate.document.pivotTables.A, anchor: {row: 9, col: 9}},
    }}});
    const proposal = preparePivotRefresh(relocated, ["A", "B"], budget());
    if (proposal.status !== "prepared") throw Error(JSON.stringify(proposal));
    prepared = preparePivotRefreshInstallation(candidate, relocated, proposal, registry, limits, new Date(0), budget());
  }
  if (prepared.status !== "prepared") throw Error(JSON.stringify(prepared));
  const sheet = prepared.state.document.sheets["sheet-2"], resolved = prepared.state.document.namedRanges[key];
  expect(sheet.gridRows).toBeGreaterThan(10);
  expect(sheet.gridCols).toBeGreaterThan(10);
  expect(decodeDocumentNameBindings(resolved.formulaBindings, resolved, prepared.state.document.sheets, budget())).toEqual(resolved.formulaBindings);
  const reader = createNameFormulaReader(budget(), registry);
  expect(reader.resolve(resolved, {sheetId: "sheet-2", cell: {row: 9, col: 0}})).toBe("=Sheet1!$B10");
  expect(reader.resolve(resolved, {sheetId: "sheet-2", cell: {row: sheet.gridRows - 1, col: sheet.gridCols - 1}}))
    .toBe(`=Sheet1!$B${sheet.gridRows}`);
  expect(candidate.document.sheets["sheet-2"].gridRows).toBe(10);
  expect(candidate.document.namedRanges[key].formulaBindings).toBe(formulaBindings);
});
