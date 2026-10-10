import {describe, expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, startLoadWorkbookRuntime} from "../index";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {createFormulaEnvironment} from "../formula-environment";
import {reconstructDocumentVisibility} from "../reconstruct-document-visibility";
import {createCalculationBudget, createComputationScopedBudget, resolveCalculationLimits} from "../model/calculation-limits";

const packs = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const registry = createFormulaEnvironment(FORMULA_FUNCTION_PACKS);
const defaults = resolveCalculationLimits();
const limitsOf = (options: Parameters<typeof resolveCalculationLimits>[0]) => resolveCalculationLimits(options);
const cancelled = {status: "rejected", code: "loadCancelled", message: "Workbook loading was cancelled."};

describe("dependency ordering is metered per formula", () => {
  async function wide() {
    const runtime = createWorkbookRuntime({...packs, rows: 40, cols: 4}, error => {throw error;});
    const writes = [{row: 0, col: 0, input: "=IF(FALSE,SUM(B1:B20),1)"}, ...Array.from({length: 20}, (_, row) => ({row, col: 1, input: "=1"}))];
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes})).status).toBe("committed");
    return runtime.snapshot().document();
  }

  it("rejects one formula with more static dependencies than the edge limit, even behind an unevaluated branch", async () => {
    const document = await wide();
    expect(loadWorkbookRuntime(document, {...packs, calculationLimits: {maxDependencyEdges: 2}}, () => {}))
      .toMatchObject({status: "rejected", code: "calculationLimit", message: "Calculation limit exceeded: maxDependencyEdges"});
    expect(loadWorkbookRuntime(document, {...packs, calculationLimits: {maxDependencyEdges: 19}}, () => {}).status).toBe("rejected");
    expect(loadWorkbookRuntime(document, {...packs, calculationLimits: {maxDependencyEdges: 20}}, () => {}).status).toBe("loaded");
  });

  it("loads many formulas that each fit the edge limit though together they exceed it", async () => {
    const runtime = createWorkbookRuntime({...packs, rows: 40, cols: 4}, error => {throw error;});
    const writes = Array.from({length: 30}, (_, row) => [{row, col: 1, input: "=1"}, {row, col: 2, input: "=2"}, {row, col: 0, input: `=B${row + 1}+C${row + 1}`}]).flat();
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes})).status).toBe("committed");
    const document = runtime.snapshot().document();
    const loaded = loadWorkbookRuntime(document, {...packs, calculationLimits: {maxDependencyEdges: 2}}, () => {});
    if (loaded.status !== "loaded") throw new Error(`Rejected: ${JSON.stringify(loaded)}`);
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 29, col: 0})?.value).toEqual({kind: "number", value: 3});
    expect(loadWorkbookRuntime(document, {...packs, calculationLimits: {maxDependencyEdges: 1}}, () => {}).status).toBe("rejected");
  });
});

describe("filter visibility reconstruction", () => {
  async function tall() {
    const runtime = createWorkbookRuntime({rows: 100_000, cols: 1}, error => {throw error;});
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "10"}]});
    const range = {start: {row: 0, col: 0}, end: {row: 99_999, col: 0}};
    expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range, hasHeaders: false,
      criteria: {0: {type: "greaterThan", value: 5}}})).status).toBe("committed");
    return runtime.snapshot().document();
  }

  it("yields to the host while walking a tall filtered range and reconstructs blank-row membership", async () => {
    const document = await tall();
    let yields = 0;
    const outcome = await startLoadWorkbookRuntime(document, {preparationScheduler: async () => {yields++;}}, error => {throw error;}).result;
    if (outcome.status !== "loaded") throw new Error(`Rejected: ${JSON.stringify(outcome)}`);
    expect(yields).toBeGreaterThanOrEqual(97);
    const filtered = outcome.runtime.snapshot().document().results.filteredRows["sheet-1"] as Record<number, boolean>;
    expect(Object.keys(filtered)).toHaveLength(99_999);
    expect([filtered[0], filtered[1], filtered[99_999]]).toEqual([undefined, true, true]);
    outcome.runtime.dispose();
  }, 60_000);

  it("can be cancelled in the middle of the walk", async () => {
    const document = await tall();
    let yields = 0, cancel: (() => void) | undefined;
    const load = startLoadWorkbookRuntime(document, {preparationScheduler: async () => {if (++yields === 40) cancel?.();}}, error => {throw error;});
    cancel = load.cancel;
    expect(await load.result).toEqual(cancelled);
    expect(yields).toBe(40);
  }, 60_000);
});

describe("conditional-format reads during visibility reconstruction are separate computations", () => {
  async function colorFiltered() {
    const runtime = new WorkbookRuntime({...packs, rows: 40, cols: 4}, error => {throw error;});
    const writes = [...Array.from({length: 6}, (_, row) => ({row, col: 0, input: String(row + 1)})), ...Array.from({length: 20}, (_, row) => ({row, col: 1, input: "1"}))];
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes});
    const range = {start: {row: 0, col: 0}, end: {row: 5, col: 0}};
    await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {ranges: [range],
      condition: {type: "formula", formula: "=SUM($B$1:$B$20)>A1+14"}, format: {bgColor: "#ff0000"}}});
    expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range, hasHeaders: false,
      criteria: {0: {type: "color", target: "bgColor", color: "#ff0000"}}})).status).toBe("committed");
    return runtime;
  }

  it("rejects when a single format computation exceeds its limit", async () => {
    const runtime = await colorFiltered();
    const state = runtime.read().state;
    expect(reconstructDocumentVisibility(state, registry, defaults, createComputationScopedBudget(defaults))).toEqual({"sheet-1": {5: true}});
    const tight = limitsOf({maxCellReads: 21});
    expect(() => reconstructDocumentVisibility(state, registry, tight, createComputationScopedBudget(tight))).toThrow("Calculation limit exceeded: maxCellReads");
    const document = runtime.snapshot().document();
    expect(loadWorkbookRuntime(document, {...packs, calculationLimits: {maxCellReads: 21}}, () => {})).toMatchObject({status: "rejected", code: "calculationLimit"});
  });

  it("loads strictly when each computation fits though the aggregate exceeds the limit", async () => {
    const runtime = await colorFiltered();
    const state = runtime.read().state, limits = limitsOf({maxCellReads: 25});
    expect(() => reconstructDocumentVisibility(state, registry, limits, createCalculationBudget(limits))).toThrow("Calculation limit exceeded: maxCellReads");
    expect(reconstructDocumentVisibility(state, registry, limits, createComputationScopedBudget(limits))).toEqual({"sheet-1": {5: true}});
    const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {...packs, calculationLimits: {maxCellReads: 25}}, () => {});
    if (loaded.status !== "loaded") throw new Error(`Rejected: ${JSON.stringify(loaded)}`);
    expect(loaded.runtime.snapshot().document().results.filteredRows["sheet-1"]).toEqual({5: true});
    loaded.runtime.dispose();
  });
});
