import {expect, it, vi} from "vitest";
import {buildDateSerial, buildTimeSerial} from "@msheet/core/temporal";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";

const sheetId = "sheet-1";

it("evaluates TODAY and NOW from the current clock and canonicalizes French aliases", async () => {
  vi.useFakeTimers({toFake: ["Date"]});
  vi.setSystemTime(new Date("2024-01-02T15:04:05Z"));
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings: {locale: "fr-FR"}, formulaFunctionPacks: fullPreset}, () => {});
  try {
    await write(runtime, 0, 0, "=AUJOURDHUI()"); await write(runtime, 0, 1, "=MAINTENANT()");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.input).toBe("=TODAY()");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.input).toBe("=NOW()");
    const expected = localSerials(new Date());
    expect(value(runtime, 0)).toBe(expected.today); expect(value(runtime, 1)).toBeCloseTo(expected.now, 10);
    vi.setSystemTime(new Date("2030-06-15T23:00:00Z"));
    checkReload(runtime);
    expect(value(runtime, 0)).toBe(expected.today); expect(value(runtime, 1)).toBeCloseTo(expected.now, 10);
  } finally {runtime.dispose(); vi.useRealTimers();}
});

it("recalculates volatile functions when the clock changes", async () => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date("2024-01-02T12:00:00Z"));
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  try {
    await write(runtime, 0, 0, "=TODAY()"); await write(runtime, 0, 1, "=NOW()");
    const firstNow = value(runtime, 1);
    vi.setSystemTime(new Date("2024-01-04T01:02:03Z"));
    await write(runtime, 1, 0, "1");
    const expected = localSerials(new Date());
    expect(value(runtime, 0)).toBe(expected.today); expect(value(runtime, 1)).toBeCloseTo(expected.now, 10);
    expect(value(runtime, 1)).not.toBe(firstNow);
  } finally {runtime.dispose(); vi.useRealTimers();}
});

it("recalculates RAND and RANDBETWEEN when volatile formulas rerun", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  const randomValues = [0.11, 0.22, 0.33, 0.44, 0.55];
  const random = vi.spyOn(Math, "random").mockImplementation(() => randomValues.shift() ?? 0);
  try {
    await write(runtime, 0, 0, "=RAND()"); await write(runtime, 0, 1, "=RANDBETWEEN(1.2,3.8)");
    const first = [value(runtime, 0), value(runtime, 1)];
    expect(first[0]).toBeGreaterThanOrEqual(0); expect(first[0]).toBeLessThan(1);
    expect([2, 3]).toContain(first[1]);
    expect(runtime.snapshot().document().results.evaluation.randomSeed).toBe(Math.floor(0.22 * 4294967296));
    await write(runtime, 1, 0, "1");
    expect(value(runtime, 0)).toBeGreaterThanOrEqual(0); expect(value(runtime, 0)).toBeLessThan(1);
    expect(value(runtime, 0)).not.toBe(first[0]); expect([2, 3]).toContain(value(runtime, 1));
    expect(runtime.snapshot().document().results.evaluation.randomSeed).toBe(Math.floor(0.33 * 4294967296));
    // Each command captures one seed; formula-owner streams replace the old
    // global random cursor. Exact history/loading must consume no new entropy.
    expect(random).toHaveBeenCalledTimes(3);
  } finally {random.mockRestore(); runtime.dispose();}
});

function value(runtime: WorkbookRuntime, col: number) {
  const cell = runtime.snapshot().cell(sheetId, {row: 0, col})?.value;
  expect(cell).toMatchObject({kind: "number"});
  if (!cell || typeof cell !== "object" || cell.kind !== "number") throw new Error("Expected volatile numeric value");
  return cell.value;
}

function localSerials(now: Date) {
  const today = buildDateSerial(now.getFullYear(), now.getMonth() + 1, now.getDate());
  return {today, now: today + buildTimeSerial(now.getHours(), now.getMinutes(), now.getSeconds())};
}

async function write(runtime: WorkbookRuntime, row: number, col: number, input: string) {
  const before = runtime.snapshot().document(), result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]});
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected volatile edit");
  const after = runtime.snapshot().document();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  checkReload(runtime);
}

function checkReload(runtime: WorkbookRuntime) {
  const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: fullPreset}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error("Expected volatile reload");
  try {
    expect(loaded.runtime.snapshot().document()).toEqual(document);
    for (const col of [0, 1]) expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col})?.value).toEqual(runtime.snapshot().cell(sheetId, {row: 0, col})?.value);
  } finally {loaded.runtime.dispose();}
}
