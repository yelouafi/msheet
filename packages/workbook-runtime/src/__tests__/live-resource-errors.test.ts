import {describe, expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {WorkbookRuntime as RuntimeWithRead} from "../WorkbookRuntime";
import {createWorkbookRuntime, importWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
import {strictReload} from "./helpers/strict-reload";
import {readStoredCell} from "../internal/cell-store";
import type {FormulaEvaluationInput} from "../model/workbook";

// A cell formula that exceeds a calculation limit shows #CALC! in a live command exactly as it does on load, and
// every export of the result reloads strictly. Only work outside a cell formula still refuses a command.

const packs = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const CALC = {kind: "error", type: "#CALC!"};
const sheetId = "sheet-1";
const num = (value: number) => ({kind: "number", value});
const at = (row: number, col: number) => ({sheetId, row, col});
const value = (runtime: WorkbookRuntime, row: number, col: number) => runtime.snapshot().cell(sheetId, {row, col})?.value;
const write = (runtime: WorkbookRuntime, ...writes: {row: number; col: number; input: string}[]) => runtime.execute({kind: "cells.write", sheetId, writes});
const create = (calculationLimits: object, rows = 60) => createWorkbookRuntime({rows, cols: 8, ...packs, calculationLimits}, error => {throw error;});
const numbers = (count: number, input = (row: number) => String(row + 1)) => Array.from({length: count}, (_, row) => ({row, col: 0, input: input(row)}));

describe("a live write of a formula over a per-formula limit", () => {
  it("commits as #CALC! with a strict export (maxCellReads: N, =SUM(A1:A{N+1}))", async () => {
    const calculationLimits = {maxCellReads: 10};
    const runtime = create(calculationLimits);
    expect((await write(runtime, ...numbers(11), {row: 0, col: 1, input: "=SUM(A1:A11)"})).status).toBe("committed");
    expect(value(runtime, 0, 1)).toMatchObject(CALC);
    const reloaded = strictReload(runtime, {...packs, calculationLimits}, [at(0, 1), at(10, 0)]);
    expect(reloaded.report).toMatchObject({resourceErrors: 1, changedCells: 0, changedFilterRows: 0, changedPivots: 0, droppedClaimCells: 0,
      samples: [{sheetId, row: 0, col: 1, reason: "resourceLimit"}]});
    expect(reloaded.values).toEqual([CALC, num(11)]);
    // The N-cell neighbour fits the same limit.
    expect((await write(runtime, {row: 1, col: 1, input: "=SUM(A1:A10)"})).status).toBe("committed");
    expect(value(runtime, 1, 1)).toEqual(num(55));
  });

  it("is also a #CALC! for a dependent, which reads it as an ordinary error value, and IFERROR catches it", async () => {
    const calculationLimits = {maxCellReads: 10};
    const runtime = create(calculationLimits);
    await write(runtime, ...numbers(12), {row: 0, col: 1, input: "=SUM(A1:A12)"});
    expect((await write(runtime, {row: 0, col: 2, input: '=IFERROR(B1,"x")'}, {row: 0, col: 3, input: "=ISERROR(B1)"}, {row: 0, col: 4, input: "=B1+1"})).status).toBe("committed");
    expect([value(runtime, 0, 2), value(runtime, 0, 3), value(runtime, 0, 4)]).toEqual(["x", true, expect.objectContaining(CALC)]);
    const reloaded = strictReload(runtime, {...packs, calculationLimits}, [at(0, 2), at(0, 3), at(0, 4)]);
    expect(reloaded.values).toEqual(["x", true, CALC]);
    expect(reloaded.report).toMatchObject({resourceErrors: 1, changedCells: 0});
  });
});

describe("volatile formulas that together cost more than the limit", () => {
  it("do not block an unrelated edit and keep their real values", async () => {
    const volatile = [{row: 0, col: 1, input: '=COUNTIF(A1:A600,">"&TODAY())'}, {row: 0, col: 2, input: '=COUNTIF(A1:A600,">"&TODAY())'}];
    const authoring = createWorkbookRuntime({rows: 700, cols: 8, ...packs}, error => {throw error;});
    await authoring.execute({kind: "cells.write", sheetId, writes: [...numbers(600, () => "99999"), ...volatile]});
    const document = JSON.parse(JSON.stringify(authoring.snapshot().document()));
    authoring.dispose();
    const calculationLimits = {maxCellReads: 2000};
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {...packs, calculationLimits}, error => {throw error;});
    if (loaded.status !== "loaded") throw new Error(`Rejected: ${JSON.stringify(loaded)}`);
    try {
      expect([value(loaded.runtime, 0, 1), value(loaded.runtime, 0, 2)]).toEqual([num(600), num(600)]);
      expect((await write(loaded.runtime, {row: 0, col: 5, input: "unrelated"})).status).toBe("committed");
      expect([value(loaded.runtime, 0, 1), value(loaded.runtime, 0, 2)]).toEqual([num(600), num(600)]);
      expect(value(loaded.runtime, 0, 5)).toBe("unrelated");
      // Control: one such formula alone (1,200 reads) costs more than half of the limit it fits in (2,000) but exceeds 1,000, so the limit is really exercised.
      const tight = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {...packs, calculationLimits: {maxCellReads: 1000}, resultAgreement: "recompute"}, error => {throw error;});
      if (tight.status !== "loaded") throw new Error("Rejected");
      expect([value(tight.runtime, 0, 1), value(tight.runtime, 0, 2)]).toEqual([expect.objectContaining(CALC), expect.objectContaining(CALC)]);
      tight.runtime.dispose();
    } finally {loaded.runtime.dispose();}
  });
});

describe("editing around a recorded #CALC!", () => {
  const limits = {maxCellReads: 10};
  /** A1:A12 = 1..12; D1 reads C1 before it aborts; D2 aborts before it reaches E1; D3 is a plain over-limit sum. */
  async function fixture() {
    const runtime = create(limits);
    await write(runtime, ...numbers(12), {row: 0, col: 2, input: "1"},
      {row: 0, col: 3, input: "=IF(C1>0,SUM(A1:A12),0)"}, {row: 1, col: 3, input: "=SUM(A1:A12)+E1"}, {row: 2, col: 3, input: "=SUM(A1:A12)"});
    return runtime;
  }

  it("commits a precedent edit and a workbook rename; the cell stays #CALC! and the export reloads strictly", async () => {
    const runtime = await fixture();
    expect([value(runtime, 0, 3), value(runtime, 1, 3), value(runtime, 2, 3)]).toEqual([expect.objectContaining(CALC), expect.objectContaining(CALC), expect.objectContaining(CALC)]);
    expect((await write(runtime, {row: 4, col: 0, input: "50"})).status).toBe("committed");
    expect((await runtime.execute({kind: "workbook.setSettings", settings: {workbookName: "Renamed"}})).status).toBe("committed");
    expect(runtime.snapshot().document().settings.workbookName).toBe("Renamed");
    expect(value(runtime, 2, 3)).toMatchObject(CALC);
    const reloaded = strictReload(runtime, {...packs, calculationLimits: limits}, [at(2, 3), at(4, 0)]);
    expect(reloaded.values).toEqual([CALC, num(50)]);
    expect(reloaded.report).toMatchObject({resourceErrors: 3, changedCells: 0});
  });

  it("recomputes when a precedent read before the abort changes, and a edit that makes the formula fit replaces #CALC! with the value", async () => {
    const runtime = await fixture();
    expect((await write(runtime, {row: 0, col: 2, input: "0"})).status).toBe("committed");
    expect(value(runtime, 0, 3)).toEqual(num(0));
    const reloaded = strictReload(runtime, {...packs, calculationLimits: limits}, [at(0, 3)]);
    expect(reloaded.values).toEqual([num(0)]);
    expect(reloaded.report).toMatchObject({resourceErrors: 2, changedCells: 0});
    // And back: the precedent change makes it exceed again.
    expect((await write(runtime, {row: 0, col: 2, input: "1"})).status).toBe("committed");
    expect(value(runtime, 0, 3)).toMatchObject(CALC);
    expect(strictReload(runtime, {...packs, calculationLimits: limits}, [at(0, 3)]).values).toEqual([CALC]);
  });

  it("keeps #CALC! without evaluating the formula again when only a cell after the abort point changes; a strict reload agrees", async () => {
    const runtime = new RuntimeWithRead({rows: 60, cols: 8, ...packs, calculationLimits: limits}, error => {throw error;});
    await write(runtime, ...numbers(12), {row: 0, col: 2, input: "1"},
      {row: 0, col: 3, input: "=IF(C1>0,SUM(A1:A12),0)"}, {row: 1, col: 3, input: "=SUM(A1:A12)+E1"});
    const record = (row: number) => {
      const found = readStoredCell<FormulaEvaluationInput>(runtime.read().state.calculation.formulaEvaluations[sheetId], row, 3);
      return found.present ? found.value : undefined;
    };
    const skipped = record(1), recomputed = record(0);
    expect(skipped).toBeDefined(); expect(recomputed).toBeDefined();
    // Evaluating a formula writes a new evaluation record; leaving it alone keeps the very same one.
    expect((await write(runtime, {row: 0, col: 2, input: "2"})).status).toBe("committed");
    expect(record(0)).not.toBe(recomputed);
    expect(record(1)).toBe(skipped);
    expect((await write(runtime, {row: 0, col: 4, input: "7"})).status).toBe("committed");
    expect(record(1)).toBe(skipped);
    expect(value(runtime, 1, 3)).toMatchObject(CALC);
    expect(value(runtime, 0, 4)).toEqual(num(7));
    const reloaded = strictReload(runtime, {...packs, calculationLimits: limits}, [at(1, 3)]);
    expect(reloaded.values).toEqual([CALC]);
    expect(reloaded.report).toMatchObject({resourceErrors: 2, changedCells: 0});
  });
});

describe("a spill anchor pushed over maxArrayCells", () => {
  it("becomes a single #CALC!, releases its cells, and frees a blocked newcomer; a strict reload agrees", async () => {
    const calculationLimits = {maxArrayCells: 5};
    const runtime = create(calculationLimits);
    // A (B1) spills B1:B3; the newcomer (A2) would spill A2:C2 across B2.
    expect((await write(runtime, {row: 0, col: 2, input: "3"}, {row: 0, col: 1, input: "=SEQUENCE(C1)"})).status).toBe("committed");
    expect((await write(runtime, {row: 1, col: 0, input: "=SEQUENCE(1,3)"})).status).toBe("committed");
    expect([value(runtime, 0, 1), value(runtime, 2, 1), value(runtime, 1, 0)]).toEqual([num(1), num(3), expect.objectContaining({kind: "error", type: "#SPILL!"})]);
    expect(strictReload(runtime, {...packs, calculationLimits}).report).toMatchObject({resourceErrors: 0, changedCells: 0});
    expect((await write(runtime, {row: 0, col: 2, input: "6"})).status).toBe("committed");
    expect(value(runtime, 0, 1)).toMatchObject(CALC);
    expect(value(runtime, 2, 1)).toBeUndefined();
    expect([value(runtime, 1, 0), value(runtime, 1, 1), value(runtime, 1, 2)]).toEqual([num(1), num(2), num(3)]);
    const reloaded = strictReload(runtime, {...packs, calculationLimits}, [at(0, 1), at(1, 0), at(1, 1), at(1, 2), at(2, 1)]);
    expect(reloaded.values).toEqual([CALC, num(1), num(2), num(3), undefined]);
    expect(reloaded.report).toMatchObject({resourceErrors: 1, changedCells: 0, droppedClaimCells: 0});
  });
});

describe("undo and redo of a commit that produced #CALC!", () => {
  it("restore the exact versions with no recompute, and both exports reload strictly", async () => {
    const calculationLimits = {maxCellReads: 10};
    const runtime = new RuntimeWithRead({rows: 60, cols: 8, ...packs, calculationLimits}, error => {throw error;});
    await write(runtime, ...numbers(12));
    const before = runtime.read().state;
    const result = await write(runtime, {row: 0, col: 1, input: "=SUM(A1:A12)"});
    if (result.status !== "committed") throw new Error(result.status);
    const after = runtime.read().state;
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toMatchObject(CALC);
    expect(strictReload(runtime, {...packs, calculationLimits}, [at(0, 1)]).values).toEqual([CALC]);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.read().state).toBe(before);
    expect(strictReload(runtime, {...packs, calculationLimits}, [at(0, 1)]).values).toEqual([undefined]);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.read().state).toBe(after);
    expect(strictReload(runtime, {...packs, calculationLimits}, [at(0, 1)]).values).toEqual([CALC]);
  });
});

describe("work outside a cell formula still refuses the command", () => {
  it("rejects a command whose cumulative non-formula work exceeds the command budget (a table's materialization)", async () => {
    // Setup fits; a later edit re-derives the table on every calculation pass and exhausts maxMaterializedCells (command budget).
    const runtime = create({maxMaterializedCells: 10});
    await write(runtime, {row: 0, col: 0, input: "Item"}, {row: 0, col: 1, input: "Derived"}, {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "3"});
    expect((await runtime.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "cells.editMany", sheetId, writes: [{row: 3, col: 0, input: "4"}, {row: 4, col: 0, input: "5"}]}))
      .toMatchObject({status: "rejected", code: "calculationLimit"});
    expect(runtime.snapshot()).toBe(before);
  });
});

describe("import", () => {
  it("shows an over-limit formula as #CALC! and the export reloads strictly", async () => {
    const authoring = createWorkbookRuntime({rows: 30, cols: 4, ...packs}, error => {throw error;});
    await authoring.execute({kind: "cells.write", sheetId, writes: [...numbers(12), {row: 0, col: 1, input: "=SUM(A1:A12)"}, {row: 1, col: 1, input: "=SUM(A1:A5)"}]});
    const {results, ...authored} = JSON.parse(JSON.stringify(authoring.snapshot().document()));
    authoring.dispose();
    const calculationLimits = {maxCellReads: 10};
    const imported = importWorkbookRuntime({authored, retainedPivots: {}, evaluation: results.evaluation}, {...packs, calculationLimits}, error => {throw error;});
    expect(imported.status).toBe("loaded");
    if (imported.status !== "loaded") return;
    try {
      expect([value(imported.runtime, 0, 1), value(imported.runtime, 1, 1)]).toEqual([expect.objectContaining(CALC), num(15)]);
      expect(imported.report).toMatchObject({resourceErrors: 1, samples: [{sheetId, row: 0, col: 1, reason: "resourceLimit"}]});
      expect(strictReload(imported.runtime, {...packs, calculationLimits}, [at(0, 1)]).values).toEqual([CALC]);
    } finally {imported.runtime.dispose();}
  });
});
