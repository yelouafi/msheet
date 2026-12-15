import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
import type {FormulaFunctionPack} from "@msheet/formula/function-pack";
import {numberBackend} from "@msheet/core/numeric";

const sheetId = "sheet-1", point = {row: 0, col: 0};
const write = (input: string, row = 0): WorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row, col: 0, input}]});

it("hydrates formula packs after construction and recalculates existing formulas", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    for (const [row, input] of ["1", "2", "=SUM(A1:A2)", "=A3*2"].entries())
      expect((await runtime.execute(write(input, row))).status).toBe("committed");
    const before = runtime.snapshot();
    expect(before.cell(sheetId, {row: 2, col: 0})?.value).toMatchObject({kind: "error", type: "#NAME?"});
    let publications = 0;
    const unsubscribe = runtime.subscribe(() => publications++);
    const {setFormulaFunctionPacks} = runtime;
    const result = await setFormulaFunctionPacks(fullPreset);
    unsubscribe();
    expect(result.status).toBe("committed"); expect(publications).toBe(1);
    if (result.status !== "committed") throw new Error("Expected function installation");
    const check = (current: WorkbookRuntime) => {
      expect(current.snapshot().cell(sheetId, {row: 2, col: 0})?.value).toEqual({kind: "number", value: 3});
      expect(current.snapshot().cell(sheetId, {row: 3, col: 0})?.value).toEqual({kind: "number", value: 6});
    };
    check(runtime);
    const after = runtime.snapshot();
    expect(before.cell(sheetId, {row: 2, col: 0})?.value).toMatchObject({kind: "error", type: "#NAME?"});
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document());
    check(runtime);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {formulaFunctionPacks: fullPreset}, () => {});
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {check(loaded.runtime); expect(loaded.runtime.snapshot().document()).toEqual(after.document());}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("hydrates persisted canonical formulas without reinterpreting localized separators", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ","},
    formulaFunctionPacks: fullPreset}, () => {});
  try {
    expect((await runtime.execute(write("=SOMME(1;2)"))).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, point)?.input).toBe("=SUM(1,2)");
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    // Native loading validates retained results with their host environment;
    // it never accepts cached values calculated by unavailable functions.
    expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected"});
    const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: fullPreset}, () => {});
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      const lazy = loaded.runtime;
      expect(lazy.snapshot().document()).toEqual(document);
      expect((await lazy.setFormulaFunctionPacks([])).status).toBe("committed");
      const before = lazy.snapshot();
      expect(before.cell(sheetId, point)?.input).toBe("=SUM(1,2)");
      const result = await lazy.setFormulaFunctionPacks(fullPreset);
      expect(result.status).toBe("committed");
      if (result.status !== "committed") throw new Error("Expected hydrated formula");
      expect(lazy.snapshot().cell(sheetId, point)).toMatchObject({input: "=SUM(1,2)", value: {kind: "number", value: 3}});
      expect(lazy.snapshot().cellEditorInput(sheetId, point)).toBe("=SOMME(1;2)");
      expect(before.cellEditorInput(sheetId, point)).toBe("=SUM(1;2)");
      await lazy.restore(result.commit.history, "undo");
      expect(lazy.snapshot().document()).toEqual(before.document());
      expect(lazy.snapshot().cellEditorInput(sheetId, point)).toBe("=SUM(1;2)");
      await lazy.restore(result.commit.history, "redo");
      expect(lazy.snapshot().cellEditorInput(sheetId, point)).toBe("=SOMME(1;2)");
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("installs functions whose formula exceeds a calculation limit, shows #CALC! and reloads strictly", async () => {
  const limits = {maxMaterializedCells: 100};
  const runtime = createWorkbookRuntime({calculationLimits: limits}, () => {});
  try {
    expect((await runtime.execute(write("=SEQUENCE(1000)"))).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toMatchObject({kind: "error", type: "#NAME?"});
    expect((await runtime.setFormulaFunctionPacks(fullPreset)).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toMatchObject({kind: "error", type: "#CALC!"});
    expect((await runtime.execute(write("=SUM(1,2)", 1))).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.value).toEqual({kind: "number", value: 3});
    const reloaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {formulaFunctionPacks: fullPreset, calculationLimits: limits}, () => {});
    expect(reloaded.status).toBe("loaded");
    if (reloaded.status === "loaded") {
      expect(reloaded.report).toMatchObject({resourceErrors: 1, changedCells: 0});
      reloaded.runtime.dispose();
    }
  } finally {runtime.dispose();}
});

it("discards suspended installation after a later edit and keeps the prior environment", async () => {
  const {runtime, started, release} = await scheduledFixture();
  try {
    const installation = runtime.setFormulaFunctionPacks(fullPreset);
    await started;
    expect(runtime.pendingCommandCount()).toBe(1);
    expect((await runtime.execute(write("new", 450))).status).toBe("committed");
    const before = runtime.snapshot(); release();
    expect(await installation).toMatchObject({status: "rejected", code: "stale"});
    expect(runtime.snapshot()).toBe(before);
    await runtime.execute(write("=SUM(1,2)", 451));
    expect(runtime.snapshot().cell(sheetId, {row: 451, col: 0})?.value).toMatchObject({kind: "error", type: "#NAME?"});
  } finally {release(); runtime.dispose();}
});

it("does not reprepare suspended authored commands using a replaced environment", async () => {
  const {runtime, started, release} = await scheduledFixture();
  try {
    const copy = runtime.execute({kind: "range.copy", sourceSheetId: sheetId, targetSheetId: sheetId,
      sourceRange: {start: point, end: {row: 399, col: 0}}, targetStart: {row: 0, col: 2}});
    await started;
    expect((await runtime.setFormulaFunctionPacks(fullPreset)).status).toBe("committed");
    const before = runtime.snapshot(); release();
    expect(await copy).toMatchObject({status: "rejected", code: "stale"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, point)?.value).toEqual({kind: "number", value: 3});
  } finally {release(); runtime.dispose();}
});

async function scheduledFixture() {
  const source = createWorkbookRuntime({rows: 500, cols: 10}, () => {});
  try {
    expect((await source.execute({kind: "cells.write", sheetId, writes: Array.from({length: 400}, (_, row) => ({row, col: 0, input: "=SUM(1,2)"}))})).status).toBe("committed");
    let start!: () => void, release!: () => void, first = true;
    const started = new Promise<void>(resolve => {start = resolve;}), pause = new Promise<void>(resolve => {release = resolve;});
    const loaded = loadWorkbookRuntime(source.snapshot().document(), {preparationScheduler: () => {
      if (!first) return Promise.resolve();
      first = false; start(); return pause;
    }}, () => {});
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    return {runtime: loaded.runtime, started, release};
  } finally {source.dispose();}
}

it("restores environments for later commands and leaves old history usable", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    const edit = await runtime.execute(write("=SUM(1,2)"));
    const install = await runtime.setFormulaFunctionPacks(fullPreset);
    if (edit.status !== "committed" || install.status !== "committed") throw new Error("Expected commits");
    await runtime.restore(install.commit.history, "undo");
    expect((await runtime.restore(edit.commit.history, "undo")).status).toBe("committed");
    expect((await runtime.restore(edit.commit.history, "redo")).status).toBe("committed");
    expect((await runtime.execute(write("=SUM(3,4)", 1))).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.value).toMatchObject({kind: "error", type: "#NAME?"});
  } finally {runtime.dispose();}
});

it("rejects fabricated environment commands without changing the live registry", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "runtime.setFormulaEnvironment", environment: {}} as unknown as WorkbookCommand)).toMatchObject({status: "rejected", code: "invalidFormulaEnvironment"});
    expect(runtime.snapshot()).toBe(before);
    await runtime.execute(write("=SUM(1,2)"));
    expect(runtime.snapshot().cell(sheetId, point)?.value).toMatchObject({kind: "error", type: "#NAME?"});
  } finally {runtime.dispose();}
});

it("replays volatile inputs and restores spill ownership when functions are removed", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: fullPreset}, () => {});
  try {
    for (const [row, input] of ["=RAND()", "=NOW()", "=SEQUENCE(3)"].entries()) await runtime.execute(write(input, row));
    const before = runtime.snapshot();
    expect((await runtime.setFormulaFunctionPacks(fullPreset)).status).toBe("unchanged");
    expect(runtime.snapshot()).toBe(before);
    expect((await runtime.setFormulaFunctionPacks(fullPreset.map(pack => ({...pack, name: `${pack.name ?? ""}-reinstalled`})))).status).toBe("committed");
    for (const row of [0, 1, 2, 3, 4]) expect(runtime.snapshot().cell(sheetId, {row, col: 0})?.value).toEqual(before.cell(sheetId, {row, col: 0})?.value);
    const installed = runtime.snapshot(), removed = await runtime.setFormulaFunctionPacks([]);
    if (removed.status !== "committed") throw new Error("Expected function removal");
    for (const row of [0, 1, 2]) expect(runtime.snapshot().cell(sheetId, {row, col: 0})?.value).toMatchObject({kind: "error", type: "#NAME?"});
    for (const row of [3, 4]) expect(runtime.snapshot().cell(sheetId, {row, col: 0})).toBeUndefined();
    await runtime.restore(removed.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(installed.document());
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 0})?.value).toEqual({kind: "number", value: 3});
  } finally {runtime.dispose();}
});

it("publishes an environment on an empty workbook and uses it for observer-queued writes", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    let queued: ReturnType<WorkbookRuntime["execute"]> | undefined;
    const unsubscribe = runtime.subscribe(() => {
      unsubscribe(); queued = runtime.execute(write("=SUM(1,2)"));
    });
    const installed = await runtime.setFormulaFunctionPacks(fullPreset);
    expect(installed.status).toBe("committed");
    if (installed.status !== "committed") throw new Error("Expected empty installation");
    expect(queued).toBeDefined(); const written = await queued;
    expect(written?.status).toBe("committed");
    if (written?.status !== "committed") throw new Error("Expected observer write");
    expect(runtime.snapshot().cell(sheetId, point)?.value).toEqual({kind: "number", value: 3});
    await runtime.restore(written.commit.history, "undo");
    await runtime.restore(installed.commit.history, "undo");
    await runtime.execute(write("=SUM(1,2)"));
    expect(runtime.snapshot().cell(sheetId, point)?.value).toMatchObject({kind: "error", type: "#NAME?"});
  } finally {runtime.dispose();}
});

it("cancels suspended installation without changing functions or history", async () => {
  const {runtime, started, release} = await scheduledFixture();
  try {
    const before = runtime.snapshot(), installation = runtime.setFormulaFunctionPacks(fullPreset);
    await started;
    expect(runtime.cancelPendingCommands()).toBe(true);
    expect(await installation).toMatchObject({status: "rejected", code: "canceled"});
    release(); await Promise.resolve();
    expect(runtime.snapshot()).toBe(before);
    await runtime.execute(write("=SUM(3,4)", 450));
    expect(runtime.snapshot().cell(sheetId, {row: 450, col: 0})?.value).toMatchObject({kind: "error", type: "#NAME?"});
  } finally {release(); runtime.dispose();}
});

it("captures host function definitions before the queued installation starts", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  const definition = {id: "hostvalue", canonicalName: "HOSTVALUE", category: "test", impl: () => numberBackend.fromNumber(5)};
  const packs: FormulaFunctionPack[] = [{functions: [definition]}];
  try {
    const pending = runtime.setFormulaFunctionPacks(packs);
    definition.impl = () => numberBackend.fromNumber(99); definition.canonicalName = "MUTATED"; packs.length = 0;
    expect((await pending).status).toBe("committed");
    await runtime.execute(write("=HOSTVALUE()"));
    expect(runtime.snapshot().cell(sheetId, point)?.value).toEqual({kind: "number", value: 5});
    await runtime.execute(write("=MUTATED()", 1));
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.value).toMatchObject({kind: "error", type: "#NAME?"});
  } finally {runtime.dispose();}
});
