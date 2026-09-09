import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("spills lifted financial helpers and recalculates after source edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "0");
    await write(1, 0, "0.05");
    await write(2, 0, "0");
    await write(0, 1, "10");
    await write(1, 1, "5");
    await write(2, 1, "0");
    await write(0, 2, "-100");
    await write(1, 2, "-100");
    await write(2, 2, "-100");
    await write(0, 3, "0");
    await write(1, 3, "100");
    await write(2, 3, "200");
    await write(0, 4, "0");
    await write(1, 4, "1");
    await write(2, 4, "0");
    await write(0, 5, "10");
    await write(1, 5, "5");
    await write(2, 5, "0");
    await write(0, 6, "1");
    await write(1, 6, "6");
    await write(2, 6, "1");
    await write(0, 7, "1.02");
    await write(1, 7, "1.1");
    await write(2, 7, "1.02");
    await write(0, 8, "16");
    await write(1, 8, "32");
    await write(2, 8, "0.5");
    await write(0, 9, "100");
    await write(1, 9, "200");
    await write(2, 9, "300");
    await write(0, 10, "0.1");
    await write(2, 10, "0.2");
    await write(0, 12, "=PV(A1:A3,B1:B3,C1:C3,D1:D3,E1:E3)");
    await write(0, 13, "=SYD(30000,7500,F1:F3,G1:G3)");
    await write(0, 14, "=DOLLARDE(H1:H3,I1:I3)");
    await write(0, 15, "=FVSCHEDULE(J1:J3,K1:K3)");

    expect(value(runtime, 0, 12)).toBe(1000);
    expect(value(runtime, 1, 12)).toBeCloseTo(
      -(-100 * 1.05 * ((1 - Math.pow(1.05, -5)) / 0.05) + 100 * Math.pow(1.05, -5)),
    );
    expect(value(runtime, 2, 12)).toBe(-200);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 12})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(value(runtime, 0, 13)).toBeCloseTo(4090.909090909091);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 13})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 1, col: 13})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 13})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 13})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);

    expect(value(runtime, 0, 14)).toBe(1.125);
    expect(value(runtime, 1, 14)).toBe(1.3125);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 14})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 14})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.DIV0);

    expect(value(runtime, 0, 15)).toBe(132);
    expect(value(runtime, 1, 15)).toBe(264);
    expect(value(runtime, 2, 15)).toBe(396);

    await write(2, 1, "4");
    await write(2, 5, "4");
    await write(1, 6, "5");
    await write(2, 8, "16");
    await write(2, 10, "0.3");

    expect(value(runtime, 2, 12)).toBe(200);
    expect(value(runtime, 1, 13)).toBeCloseTo(1500);
    expect(value(runtime, 2, 13)).toBeCloseTo(9000);
    expect(value(runtime, 2, 14)).toBe(1.125);
    expect(value(runtime, 0, 15)).toBeCloseTo(143);
    expect(value(runtime, 1, 15)).toBeCloseTo(286);
    expect(value(runtime, 2, 15)).toBeCloseTo(429);
  });
});

it("spills lifted PV results with omitted defaults and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "0");
    await write(1, 0, "0.05");
    await write(2, 0, "0");
    await write(0, 1, "10");
    await write(1, 1, "5");
    await write(2, 1, "0");
    await write(0, 2, "-100");
    await write(1, 2, "-100");
    await write(2, 2, "-100");
    await write(0, 12, "=PV(A1:A3,B1:B3,C1:C3)");

    expect(value(runtime, 0, 12)).toBe(1000);
    expect(value(runtime, 1, 12)).toBeCloseTo(
      -(-100 * ((1 - Math.pow(1.05, -5)) / 0.05)),
    );
    expect(value(runtime, 2, 12)).toBe(0);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 12})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    await write(1, 0, "0");
    await write(2, 1, "4");

    expect(value(runtime, 1, 12)).toBe(500);
    expect(value(runtime, 2, 12)).toBe(400);
  });
});

function value(runtime: WorkbookRuntime, row: number, col: number) {
  const value = runtime.snapshot().cell(sheetId, {row, col})?.value;
  return value && typeof value === "object" && value.kind === "number" ? value.value : value;
}
async function scenario(run: (runtime: WorkbookRuntime, write: (row: number, col: number, input: string) => Promise<void>) => Promise<void>) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  async function write(row: number, col: number, input: string) {
    const before = runtime.snapshot(), result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    expect(["committed", "unchanged"]).toContain(result.status);
    const after = runtime.snapshot().document();
    if (result.status === "committed") {
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    } else expect(runtime.snapshot()).toBe(before);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: fullPreset}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected financial array reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 3; r++) for (let c = 0; c < Math.min(16, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
