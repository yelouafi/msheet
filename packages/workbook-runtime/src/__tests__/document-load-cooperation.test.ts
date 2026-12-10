import {describe, expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, startLoadWorkbookRuntime} from "../index";
import {WorkbookRuntime} from "../WorkbookRuntime";

const packs = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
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

  it("loads a tall stored snapshot without evaluating blank-row membership", async () => {
    const document = await tall();
    let yields = 0;
    const outcome = await startLoadWorkbookRuntime(document, {preparationScheduler: async () => {yields++;}}, error => {throw error;}).result;
    if (outcome.status !== "loaded") throw new Error(`Rejected: ${JSON.stringify(outcome)}`);
    expect(yields).toBeGreaterThan(0);
    const filtered = outcome.runtime.snapshot().sheet("sheet-1").filteredRows as Record<number, boolean>;
    expect(Object.keys(filtered)).toHaveLength(99_999);
    expect([filtered[0], filtered[1], filtered[99_999]]).toEqual([undefined, true, true]);
    outcome.runtime.dispose();
  }, 60_000);

  it("can be cancelled while loading stored snapshots", async () => {
    const document = await tall();
    let yields = 0, cancel: (() => void) | undefined;
    const load = startLoadWorkbookRuntime(document, {preparationScheduler: async () => {if (++yields === 2) cancel?.();}}, error => {throw error;});
    cancel = load.cancel;
    expect(await load.result).toEqual(cancelled);
    expect(yields).toBe(2);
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

  it("loads snapshots without re-running a format computation above the read limit", async () => {
    const runtime = await colorFiltered();
    const document = runtime.snapshot().document();
    const loaded = loadWorkbookRuntime(document, packs, () => {});
    if (loaded.status !== "loaded") throw new Error(`Rejected: ${JSON.stringify(loaded)}`);
    expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({5: true});
    loaded.runtime.dispose();
    const limited = loadWorkbookRuntime(document, {...packs, calculationLimits: {maxCellReads: 21}}, () => {});
    expect(limited.status).toBe("loaded");
    if (limited.status !== "loaded") throw Error(limited.message);
    expect(limited.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({5: true});
    limited.runtime.dispose();
  });

  it("loads strictly when each computation fits though the aggregate exceeds the limit", async () => {
    const runtime = await colorFiltered();
    const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {...packs, calculationLimits: {maxCellReads: 25}}, () => {});
    if (loaded.status !== "loaded") throw new Error(`Rejected: ${JSON.stringify(loaded)}`);
    expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({5: true});
    loaded.runtime.dispose();
  });
});
