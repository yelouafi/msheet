import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("spills lifted financial depreciation helpers and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1000000");
    await write(1, 0, "1000");
    await write(2, 0, "0");
    await write(0, 1, "100000");
    await write(1, 1, "100");
    await write(2, 1, "0");
    await write(0, 2, "6");
    await write(1, 2, "5");
    await write(2, 2, "5");
    await write(0, 3, "1");
    await write(1, 3, "6");
    await write(2, 3, "1");
    await write(0, 4, "7");
    await write(1, 4, "12");
    await write(2, 4, "12");
    await write(0, 5, "2400");
    await write(1, 5, "2400");
    await write(2, 5, "2400");
    await write(0, 6, "300");
    await write(1, 6, "300");
    await write(2, 6, "300");
    await write(0, 7, "3650");
    await write(1, 7, "10");
    await write(2, 7, "10");
    await write(0, 8, "1");
    await write(1, 8, "10");
    await write(2, 8, "0");
    await write(0, 9, "0");
    await write(1, 9, "0");
    await write(2, 9, "6");
    await write(0, 10, "1");
    await write(1, 10, "0.875");
    await write(2, 10, "10");
    await write(0, 11, "2");
    await write(1, 11, "1.5");
    await write(2, 11, "2");
    await write(0, 12, "=TRUE");
    await write(0, 13, "=DB(A1:A3,B1:B3,C1:C3,D1:D3,E1:E3)");
    await write(0, 14, "=DDB(F1:F3,G1:G3,H1:H3,I1:I3)");
    await write(0, 15, "=VDB(F1:F3,G1:G3,H1:H3,J1:J3,K1:K3,L1:L3,M1)");

    expect(value(runtime, 0, 13)).toBeCloseTo(186083.33333333334, 12);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 13})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 1, col: 13})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);
    expect(value(runtime, 2, 13)).toBe(0);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 13})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(value(runtime, 0, 14)).toBeCloseTo(1.3150684931506849, 12);
    expect(value(runtime, 1, 14)).toBeCloseTo(22.122547200000042, 12);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 14})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 14})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);

    expect(value(runtime, 0, 15)).toBeCloseTo(1.3150684931506849, 12);
    expect(value(runtime, 1, 15)).toBeCloseTo(315, 12);
    expect(value(runtime, 2, 15)).toBeCloseTo(329.1456000000001, 12);

    await write(1, 3, "5");
    await write(2, 8, "1");
    await write(1, 11, "2");

    expect(value(runtime, 1, 13)).toBeCloseTo(58.49837512884903, 12);
    expect(value(runtime, 2, 14)).toBe(480);
    expect(value(runtime, 1, 15)).toBeCloseTo(420, 12);
  });
});

it("spills lifted financial TVM follow-ons and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "0.008333333333333333");
    await write(1, 0, "0.05");
    await write(2, 0, "0");
    await write(0, 1, "1");
    await write(1, 1, "0");
    await write(2, 1, "1");
    await write(0, 2, "24");
    await write(1, 2, "12");
    await write(2, 2, "10");
    await write(0, 3, "2000");
    await write(1, 3, "1000");
    await write(2, 3, "1000");
    await write(0, 4, "0.05");
    await write(1, 4, "0.008333333333333333");
    await write(2, 4, "0");
    await write(0, 5, "1");
    await write(1, 5, "1");
    await write(2, 5, "1");
    await write(0, 6, "10");
    await write(1, 6, "36");
    await write(2, 6, "10");
    await write(0, 7, "1000");
    await write(1, 7, "8000");
    await write(2, 7, "1000");
    await write(0, 8, "0");
    await write(1, 8, "0");
    await write(2, 8, "0");
    await write(0, 9, "1");
    await write(1, 9, "0");
    await write(2, 9, "0");
    await write(0, 10, "0.05");
    await write(1, 10, "0.05");
    await write(2, 10, "0.05");
    await write(0, 11, "1");
    await write(1, 11, "6");
    await write(2, 11, "1");
    await write(0, 12, "10");
    await write(1, 12, "6");
    await write(2, 12, "0");
    await write(0, 13, "1000");
    await write(1, 13, "200");
    await write(2, 13, "100");
    await write(0, 14, "0.0525");
    await write(1, 14, "0.1");
    await write(2, 14, "=TRUE");
    await write(0, 15, "4");
    await write(1, 15, "12");
    await write(2, 15, "4");
    await write(0, 16, "0.05354266737075819");
    await write(1, 16, "0.10471306744129683");
    await write(2, 16, "oops");
    await write(0, 17, "4");
    await write(1, 17, "12");
    await write(2, 17, "4");
    await write(0, 18, "0.1");
    await write(1, 18, "0.05");
    await write(2, 18, "=TRUE");
    await write(0, 19, "100");
    await write(1, 19, "100");
    await write(2, 19, "100");
    await write(0, 20, "121");
    await write(1, 20, "110.25");
    await write(2, 20, "121");
    await write(0, 22, "=PPMT(A1:A3,B1:B3,C1:C3,D1:D3)");
    await write(0, 23, "=IPMT(E1:E3,F1:F3,G1:G3,H1:H3,I1:I3,J1:J3)");
    await write(0, 24, "=ISPMT(K1:K3,L1:L3,M1:M3,N1:N3)");
    await write(0, 25, "=EFFECT(O1:O3,P1:P3)");
    await write(0, 26, "=NOMINAL(Q1:Q3,R1:R3)");
    await write(0, 27, "=PDURATION(S1:S3,T1:T3,U1:U3)");

    expect(value(runtime, 0, 22)).toBeCloseTo(-75.62318600836664, 12);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 22})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 1, col: 22})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);
    expect(value(runtime, 2, 22)).toBe(-100);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 22})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(value(runtime, 0, 23)).toBe(0);
    expect(value(runtime, 1, 23)).toBeCloseTo(-66.66666666666667, 12);
    expect(value(runtime, 2, 23)).toBe(0);

    expect(value(runtime, 0, 24)).toBe(-45);
    expect(value(runtime, 1, 24)).toBe(0);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 24})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 24})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.DIV0);

    expect(value(runtime, 0, 25)).toBeCloseTo(0.05354266737075819, 12);
    expect(value(runtime, 1, 25)).toBeCloseTo(0.10471306744129683, 12);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 25})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 25})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);

    expect(value(runtime, 0, 26)).toBeCloseTo(0.0525, 12);
    expect(value(runtime, 1, 26)).toBeCloseTo(0.1, 12);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 26})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 26})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);

    expect(value(runtime, 0, 27)).toBeCloseTo(2, 12);
    expect(value(runtime, 1, 27)).toBeCloseTo(2, 12);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 27})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 27})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);

    await write(1, 1, "1");
    await write(2, 12, "10");
    await write(2, 14, "0.08");
    await write(2, 16, "0.08243215999999998");
    await write(2, 18, "0.1");

    expect(value(runtime, 1, 22)).toBeCloseTo(-62.82541002081534, 12);
    expect(value(runtime, 2, 24)).toBeCloseTo(-4.5, 12);
    expect(value(runtime, 2, 25)).toBeCloseTo(0.08243215999999998, 12);
    expect(value(runtime, 2, 26)).toBeCloseTo(0.08, 12);
    expect(value(runtime, 2, 27)).toBeCloseTo(2, 12);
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
    if (loaded.status !== "loaded") throw new Error("Expected depreciation/TVM array reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 3; r++) for (let c = 0; c < Math.min(28, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
