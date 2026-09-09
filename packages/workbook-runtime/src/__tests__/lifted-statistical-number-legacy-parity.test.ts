import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
import {buildDateSerial, buildTimeSerial} from "@msheet/core/temporal";
const sheetId = "sheet-1";

it("spills lifted statistical selector helpers and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(1, 0, "2");
    await write(2, 0, "3");
    await write(3, 0, "4");
    await write(4, 0, "5");
    await write(0, 1, "0.25");
    await write(1, 1, "0.5");
    await write(2, 1, "0.75");
    await write(0, 2, "1");
    await write(1, 2, "3");
    await write(2, 2, "5");
    await write(0, 3, "1");
    await write(1, 3, "3");
    await write(2, 3, "5");
    await write(0, 4, "3");
    await write(1, 4, "3");
    await write(2, 4, "3");
    await write(0, 5, "2");
    await write(1, 5, "0");
    await write(2, 5, "1");
    await write(0, 6, "3");
    await write(1, 6, "3");
    await write(2, 6, "3");
    await write(0, 7, "2");
    await write(1, 7, "0");
    await write(2, 7, "1");
    await write(0, 8, "0.2");
    await write(1, 8, "0.4");
    await write(2, 8, "1");
    await write(0, 9, "5");
    await write(1, 9, "4");
    await write(2, 9, "2");
    await write(3, 9, "2");
    await write(4, 9, "1");
    await write(0, 10, "2");
    await write(1, 10, "2");
    await write(0, 11, "0");
    await write(1, 11, "1");
    await write(0, 12, "0.2");
    await write(1, 12, "oops");
    await write(2, 12, "0.4");
    await write(0, 13, "=PERCENTILE.INC(A1:A5,B1:B3)");
    await write(0, 18, "=PERCENTILE.EXC(A1:A5,B1:B3)");
    await write(0, 14, "=LARGE(A1:A5,C1:C3)");
    await write(0, 15, "=STANDARDIZE(D1:D3,E1:E3,F1:F3)");
    await write(0, 16, "=TRIMMEAN(A1:A5,I1:I3)");
    await write(0, 17, "=RANK.AVG(K1:K2,J1:J5,L1:L2)");
    await write(0, 19, "=TRIMMEAN(A1:A5,M1:M3)");
    await write(0, 20, "=RANK.EQ(K1:K2,J1:J5,L1:L2)");

    expect(value(runtime, 0, 13)).toBe(2);
    expect(value(runtime, 1, 13)).toBe(3);
    expect(value(runtime, 2, 13)).toBe(4);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 13})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(value(runtime, 0, 18)).toBe(1.5);
    expect(value(runtime, 1, 18)).toBe(3);
    expect(value(runtime, 2, 18)).toBe(4.5);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 18})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(value(runtime, 0, 14)).toBe(5);
    expect(value(runtime, 1, 14)).toBe(3);
    expect(value(runtime, 2, 14)).toBe(1);

    expect(value(runtime, 0, 15)).toBe(-1);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 15})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 1, col: 15})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);
    expect(value(runtime, 2, 15)).toBe(2);

    expect(value(runtime, 0, 16)).toBe(3);
    expect(value(runtime, 1, 16)).toBe(3);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 16})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 16})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);

    expect(value(runtime, 0, 17)).toBe(3.5);
    expect(value(runtime, 1, 17)).toBe(2.5);

    expect(value(runtime, 0, 19)).toBe(3);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 19})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 1, col: 19})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);
    expect(value(runtime, 2, 19)).toBe(3);

    expect(value(runtime, 0, 20)).toBe(3);
    expect(value(runtime, 1, 20)).toBe(2);

    await write(4, 0, "9");
    await write(2, 1, "1");
    await write(2, 2, "4");
    await write(2, 5, "2");
    await write(2, 8, "0.4");
    await write(1, 10, "4");

    expect(value(runtime, 2, 13)).toBe(9);
    expect(value(runtime, 0, 18)).toBe(1.5);
    expect(value(runtime, 1, 18)).toBe(3);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 18})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 18})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);
    expect(value(runtime, 2, 14)).toBe(2);
    expect(value(runtime, 2, 15)).toBe(1);
    expect(value(runtime, 2, 16)).toBe(3);
    expect(value(runtime, 1, 17)).toBe(4);
    expect(value(runtime, 0, 19)).toBe(3.8);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 19})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 1, col: 19})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);
    expect(value(runtime, 2, 19)).toBe(3);
    expect(value(runtime, 0, 20)).toBe(3);
    expect(value(runtime, 1, 20)).toBe(4);
  });
});

it("spills lifted VALUE results and preserves per-cell parse errors", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1.5");
    await write(1, 0, "2024-01-02 15:04:05");
    await write(2, 0, "oops");
    await write(0, 3, "=VALUE(A1:A3)");

    expect(value(runtime, 0, 3)).toBe(1.5);
    expect(value(runtime, 1, 3)).toBeCloseTo(
      buildDateSerial(2024, 1, 2) + buildTimeSerial(15, 4, 5),
    );
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 3})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 3})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });
  });
});

it("spills lifted NUMBERVALUE defaults and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1.5");
    await write(1, 0, "2,500.25");
    await write(2, 0, "oops");
    await write(0, 3, "=NUMBERVALUE(A1:A3)");

    expect(value(runtime, 0, 3)).toBe(1.5);
    expect(value(runtime, 1, 3)).toBe(2500.25);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 3})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 3})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    await write(2, 0, "3,250.5");

    expect(value(runtime, 2, 3)).toBe(3250.5);
  });
});

it("spills lifted SERIESSUM and NUMBERVALUE results and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "2");
    await write(1, 0, "3");
    await write(2, 0, "4");
    await write(0, 1, "0");
    await write(1, 1, "1");
    await write(2, 1, "0");
    await write(0, 2, "1");
    await write(1, 2, "2");
    await write(2, 2, "1");
    await write(0, 3, "1");
    await write(0, 4, "2");
    await write(0, 5, "1,5");
    await write(1, 5, "2.500,25");
    await write(2, 5, "3|250~5");
    await write(0, 6, ",");
    await write(1, 6, ",");
    await write(2, 6, "~");
    await write(0, 7, ".");
    await write(1, 7, ".");
    await write(2, 7, "|");

    await write(0, 8, "=SERIESSUM(A1:A3,B1:B3,C1:C3,D1:E1)");
    await write(0, 9, "=NUMBERVALUE(F1:F3,G1:G3,H1:H3)");

    expect(value(runtime, 0, 8)).toBe(5);
    expect(value(runtime, 1, 8)).toBe(57);
    expect(value(runtime, 2, 8)).toBe(9);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 8})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(value(runtime, 0, 9)).toBe(1.5);
    expect(value(runtime, 1, 9)).toBe(2500.25);
    expect(value(runtime, 2, 9)).toBe(3250.5);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 9})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    await write(1, 1, "0");
    await write(2, 7, "~");

    expect(value(runtime, 1, 8)).toBe(19);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 9})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 9})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);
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
    if (loaded.status !== "loaded") throw new Error("Expected statistical/number array reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 5; r++) for (let c = 0; c < Math.min(21, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
