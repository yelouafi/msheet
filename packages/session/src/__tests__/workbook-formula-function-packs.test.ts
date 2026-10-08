import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {numberBackend} from "@msheet/core/numeric";
import type {FormulaFunctionPack} from "@msheet/formula/function-pack";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookFormulaAssistReadModel} from "../workbook-formula-assist";

const sheetId = "sheet-1", point = {row: 0, col: 0};
const write = (input: string, row = 0) => ({kind: "cells.write" as const, sheetId, writes: [{row, col: 0, input}]});

it("orders host function installation with edits and undo while publishing coherent history", async () => {
  const session = createWorkbookSession({}, () => {}), observed: number[] = [];
  session.subscribe(snapshot => {expect(session.snapshot()).toBe(snapshot); observed.push(snapshot.history.undoDepth);});
  try {
    const first = session.execute(write("=SUM(1,2)"));
    const installation = session.setFormulaFunctionPacks(fullPreset);
    const second = session.execute(write("=A1*2", 1));
    const undo = session.undo();
    expect((await first).status).toBe("committed");
    const installed = await installation;
    expect(installed.status).toBe("committed");
    if (installed.status !== "committed") throw new Error("Expected installation");
    expect(installed.commit.before.cell(sheetId, point)?.value).toMatchObject({kind: "error", type: "#NAME?"});
    expect(installed.commit.after.cell(sheetId, point)?.value).toEqual({kind: "number", value: 3});
    const edited = await second;
    if (edited.status !== "committed") throw new Error("Expected dependent write");
    expect(edited.commit.after.cell(sheetId, {row: 1, col: 0})?.value).toEqual({kind: "number", value: 6});
    expect((await undo)?.status).toBe("committed");
    expect(observed).toEqual([1, 2, 3, 2]);
    expect(session.snapshot().workbook.document()).toEqual(installed.commit.after.document());
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(installed.commit.before.document());
    expect(session.snapshot().workbook.cell(sheetId, point)?.value).toMatchObject({kind: "error", type: "#NAME?"});
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(installed.commit.after.document());
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(edited.commit.after.document());
  } finally {session.dispose();}
});

it("captures host definitions before the session queue reaches installation", async () => {
  const session = createWorkbookSession({}, () => {});
  const definition = {id: "hostvalue", canonicalName: "HOSTVALUE", category: "test", impl: () => numberBackend.fromNumber(7)};
  const packs: FormulaFunctionPack[] = [{functions: [definition]}];
  try {
    const first = session.execute(write("before"));
    const {setFormulaFunctionPacks} = session;
    const installation = setFormulaFunctionPacks(packs);
    definition.impl = () => numberBackend.fromNumber(99); packs.length = 0;
    await first;
    expect((await installation).status).toBe("committed");
    await session.execute(write("=HOSTVALUE()"));
    expect(session.snapshot().workbook.cell(sheetId, point)?.value).toEqual({kind: "number", value: 7});
  } finally {session.dispose();}
});

it("leaves history and the previous function environment intact after rejected installation", async () => {
  const session = createWorkbookSession({calculationLimits: {maxMaterializedCells: 100}}, () => {});
  try {
    await session.execute(write("=SEQUENCE(1000)"));
    const before = session.snapshot();
    expect(await session.setFormulaFunctionPacks(fullPreset)).toMatchObject({status: "rejected", code: "calculationLimit"});
    expect(session.snapshot()).toBe(before);
    await session.execute(write("=SUM(1,2)", 1));
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 0})?.value).toMatchObject({kind: "error", type: "#NAME?"});
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  } finally {session.dispose();}
});

it("cancels a suspended installation and releases the session queue for later edits", async () => {
  const source = createWorkbookSession({rows: 500, cols: 10}, () => {});
  await source.execute({kind: "cells.write", sheetId, writes: Array.from({length: 400}, (_, row) => ({row, col: 0, input: "=SUM(1,2)"}))});
  const document = source.snapshot().workbook.document(); source.dispose();
  let start!: () => void, release!: () => void, first = true;
  const started = new Promise<void>(resolve => {start = resolve;}), pause = new Promise<void>(resolve => {release = resolve;});
  const loaded = loadWorkbookSession(document, {preparationScheduler: () => {
    if (!first) return Promise.resolve();
    first = false; start(); return pause;
  }}, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  const session = loaded.session;
  try {
    const before = session.snapshot(), installation = session.setFormulaFunctionPacks(fullPreset);
    await started;
    const edited = session.execute(write("=SUM(3,4)", 450));
    expect(session.cancelPendingCommands()).toBe(true);
    expect(await installation).toMatchObject({status: "rejected", code: "canceled"});
    release();
    expect((await edited).status).toBe("committed");
    expect(session.snapshot().history).toEqual({undoDepth: 1, redoDepth: 0});
    expect(session.snapshot().workbook.cell(sheetId, {row: 450, col: 0})?.value).toMatchObject({kind: "error", type: "#NAME?"});
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  } finally {release(); session.dispose();}
});

it("updates formula assistance while preserving active drafts and retained snapshots", async () => {
  const session = createWorkbookSession({}, () => {});
  const labels = (snapshot: ReturnType<typeof session.snapshot>) => {
    const assist = getWorkbookFormulaAssistReadModel(snapshot);
    return assist.status === "available" ? assist.result.autocomplete?.suggestions.map(item => item.label) ?? [] : [];
  };
  try {
    session.beginEdit("=SU"); const before = session.snapshot();
    expect(labels(before)).not.toContain("SUM");
    await session.setFormulaFunctionPacks(fullPreset);
    expect(session.snapshot().editing).toEqual(before.editing);
    expect(labels(session.snapshot())).toContain("SUM");
    expect(labels(before)).not.toContain("SUM");
    await session.undo();
    expect(session.snapshot().editing).toEqual(before.editing);
    expect(labels(session.snapshot())).not.toContain("SUM");
    await session.redo();
    expect(labels(session.snapshot())).toContain("SUM");
  } finally {session.dispose();}
});
