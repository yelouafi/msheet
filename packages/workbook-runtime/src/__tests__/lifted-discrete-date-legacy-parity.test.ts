import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
import {buildDateSerial} from "@msheet/core/temporal";
const sheetId = "sheet-1";

it("spills lifted discrete math helpers and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "3");
    await write(1, 0, "-1");
    await write(2, 0, "4");
    await write(3, 0, "0.5");
    await write(0, 1, "1");
    await write(1, 1, "2");
    await write(2, 1, "1");
    await write(3, 1, "-1");
    await write(0, 2, "5");
    await write(1, 2, "7");
    await write(2, 2, "8");
    await write(0, 3, "3");
    await write(1, 3, "2");
    await write(2, 3, "-1");
    await write(0, 4, "1");
    await write(1, 4, "3");
    await write(2, 4, "5");
    await write(0, 5, "1");
    await write(1, 5, "4");
    await write(2, 5, "4");
    await write(0, 7, "=EVEN(A1:A4)");
    await write(0, 8, "=FACT(A1:A4)");
    await write(0, 9, "=COMBIN(A1:A4,B1:B4)");
    await write(0, 10, "=BITAND(C1:C3,D1:D3)");
    await write(0, 11, "=DELTA(E1:E3,F1:F3)");

    expect(value(runtime, 0, 7)).toBe(4);
    expect(value(runtime, 1, 7)).toBe(-2);
    expect(value(runtime, 2, 7)).toBe(4);
    expect(value(runtime, 3, 7)).toBe(2);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 7})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(value(runtime, 0, 8)).toBe(6);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 8})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 1, col: 8})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);
    expect(value(runtime, 2, 8)).toBe(24);
    expect(value(runtime, 3, 8)).toBe(1);

    expect(value(runtime, 0, 9)).toBe(3);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 9})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 1, col: 9})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);
    expect(value(runtime, 2, 9)).toBe(4);
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 9})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 3, col: 9})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);

    expect(value(runtime, 0, 10)).toBe(1);
    expect(value(runtime, 1, 10)).toBe(2);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 10})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 10})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);

    expect(value(runtime, 0, 11)).toBe(1);
    expect(value(runtime, 1, 11)).toBe(0);
    expect(value(runtime, 2, 11)).toBe(0);

    await write(1, 0, "5");
    await write(3, 1, "0");
    await write(2, 3, "4");
    await write(1, 5, "3");

    expect(value(runtime, 1, 7)).toBe(6);
    expect(value(runtime, 1, 8)).toBe(120);
    expect(value(runtime, 3, 9)).toBe(1);
    expect(value(runtime, 2, 10)).toBe(0);
    expect(value(runtime, 1, 11)).toBe(1);
  });
});

it("spills lifted date helpers and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "2024");
    await write(1, 0, "2024");
    await write(2, 0, "-1");
    await write(0, 1, "1");
    await write(1, 1, "2");
    await write(2, 1, "1");
    await write(0, 2, "2");
    await write(1, 2, "29");
    await write(2, 2, "1");
    await write(0, 3, "2024-01-02 13:04:05");
    await write(1, 3, "2024-01-03 00:30:00");
    await write(2, 3, "bad");
    await write(0, 4, `${buildDateSerial(2024, 1, 1)}`);
    await write(1, 4, `${buildDateSerial(2024, 1, 2)}`);
    await write(2, 4, `${buildDateSerial(2024, 1, 3)}`);
    await write(0, 5, "1");
    await write(1, 5, "2");
    await write(2, 5, "3");
    await write(0, 6, `${buildDateSerial(2024, 1, 1)}`);
    await write(1, 6, `${buildDateSerial(2024, 1, 10)}`);
    await write(2, 6, `${buildDateSerial(2024, 1, 1)}`);
    await write(0, 7, "5");
    await write(1, 7, "-5");
    await write(2, 7, "5");
    await write(0, 8, "1");
    await write(1, 8, "11");
    await write(2, 8, '="0000011"');
    await write(0, 9, `${buildDateSerial(2024, 1, 3)}`);
    await write(1, 9, `${buildDateSerial(2024, 1, 8)}`);
    await write(0, 10, `${buildDateSerial(2012, 1, 1)}`);
    await write(1, 10, `${buildDateSerial(2024, 1, 1)}`);
    await write(2, 10, `${buildDateSerial(2024, 1, 31)}`);
    await write(0, 11, `${buildDateSerial(2012, 7, 30)}`);
    await write(1, 11, `${buildDateSerial(2024, 1, 10)}`);
    await write(2, 11, `${buildDateSerial(2024, 2, 29)}`);
    await write(0, 12, "0");
    await write(1, 12, "1");
    await write(2, 12, "4");
    await write(0, 13, "0");
    await write(1, 13, "1655906710");
    await write(2, 13, "1655906568893");
    await write(0, 14, "2");
    await write(1, 14, "1");
    await write(2, 14, "2");
    await write(0, 16, "=DATE(A1:A3,B1:B3,C1:C3)");
    await write(0, 17, "=HOUR(D1:D3)");
    await write(0, 18, "=WEEKDAY(E1:E3,F1:F3)");
    await write(0, 19, "=WORKDAY.INTL(G1:G3,H1:H3,I1:I3,J1:J2)");
    await write(0, 20, "=YEARFRAC(K1:K3,L1:L3,M1:M3)");
    await write(0, 21, "=EPOCHTODATE(N1:N3,O1:O3)");

    expect(value(runtime, 0, 16)).toBe(buildDateSerial(2024, 1, 2));
    expect(value(runtime, 1, 16)).toBe(buildDateSerial(2024, 2, 29));
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 16})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 16})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 16})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(value(runtime, 0, 17)).toBe(13);
    expect(value(runtime, 1, 17)).toBe(0);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 17})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 17})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);

    expect(value(runtime, 0, 18)).toBe(2);
    expect(value(runtime, 1, 18)).toBe(2);
    expect(value(runtime, 2, 18)).toBe(2);

    expect(value(runtime, 0, 19)).toBe(buildDateSerial(2024, 1, 10));
    expect(value(runtime, 1, 19)).toBe(buildDateSerial(2024, 1, 2));
    expect(value(runtime, 2, 19)).toBe(buildDateSerial(2024, 1, 10));

    expect(value(runtime, 0, 20)).toBeCloseTo(0.5805555556, 10);
    expect(value(runtime, 1, 20)).toBeCloseTo(9 / 366, 10);
    expect(value(runtime, 2, 20)).toBeCloseTo(29 / 360, 10);

    expect(value(runtime, 0, 21)).toBe(buildDateSerial(1970, 1, 1));
    expect(value(runtime, 1, 21)).toBeCloseTo(
      buildDateSerial(2022, 6, 22) + (((14 * 3600) + (5 * 60) + 10) / (24 * 60 * 60)),
      10,
    );
    expect(value(runtime, 2, 21)).toBeCloseTo(
      buildDateSerial(2022, 6, 22) + (((14 * 3600) + (2 * 60) + 48.893) / (24 * 60 * 60)),
      10,
    );

    await write(2, 0, "2024");
    await write(2, 2, "15");
    await write(2, 3, "2024-01-04 05:06:07");
    await write(2, 5, "2");
    await write(2, 7, "4");
    await write(1, 12, "3");
    await write(2, 13, "0");

    expect(value(runtime, 2, 16)).toBe(buildDateSerial(2024, 1, 15));
    expect(value(runtime, 2, 17)).toBe(5);
    expect(value(runtime, 2, 18)).toBe(3);
    expect(value(runtime, 2, 19)).toBe(buildDateSerial(2024, 1, 9));
    expect(value(runtime, 1, 20)).toBeCloseTo(9 / 365, 10);
    expect(value(runtime, 2, 21)).toBe(buildDateSerial(1970, 1, 1));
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
    if (loaded.status !== "loaded") throw new Error("Expected discrete/date array reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 4; r++) for (let c = 0; c < Math.min(22, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
