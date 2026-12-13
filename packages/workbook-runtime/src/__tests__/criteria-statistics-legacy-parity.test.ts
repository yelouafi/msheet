import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand, type WorkbookRuntimeOptions} from "../index";

const sheetId = "sheet-1";
type Write = (row: number, col: number, input: string) => Promise<void>;

it("evaluates criteria aggregate functions and canonicalizes French aliases", async () => {
  await scenario(async (runtime, write) => {
    for (const [col, values] of [["pommes", "poires", "pomelos"], ["Tom", "Tom", "Sarah"], ["10", "20", "30"]].entries())
      for (const [row, input] of values.entries()) await write(row, col, input);
    const formulas = [
      ['=SOMME.SI(A1:A3;"po*";C1:C3)', '=SUMIF(A1:A3,"po*",C1:C3)', 60],
      ['=NB.SI(A1:A3;"po*")', '=COUNTIF(A1:A3,"po*")', 3],
      ['=SOMME.SI.ENS(C1:C3;A1:A3;"po*";B1:B3;"Tom")', '=SUMIFS(C1:C3,A1:A3,"po*",B1:B3,"Tom")', 30],
      ['=MOYENNE.SI.ENS(C1:C3;A1:A3;"po*";B1:B3;"Tom")', '=AVERAGEIFS(C1:C3,A1:A3,"po*",B1:B3,"Tom")', 15],
      ['=SOUS.TOTAL(9;C1:C3)', '=SUBTOTAL(9,C1:C3)', 60],
    ] as const;
    for (const [row, [input]] of formulas.entries()) await write(row, 3, input);
    for (const [row, [, input, expected]] of formulas.entries()) {
      expect(runtime.snapshot().cell(sheetId, {row, col: 3})?.input).toBe(input);
      number(runtime, row, 3, expected);
    }
  }, {locale: "fr-FR", decimalSeparator: ","});
});

it("evaluates database criteria formulas under a non-field criteria label", async () => {
  await scenario(async (runtime, write) => {
    for (const [row, values] of [["Tree", "Yield"], ["Apple", "10"], ["Pear", "20"], ["Apple", "14"], ["Cherry", "9"]].entries())
      for (const [col, input] of values.entries()) await write(row, col, input);
    await write(0, 3, "Match"); await write(1, 3, '=A2="Apple"');
    await write(0, 4, '=DSUM(A1:B5,"Yield",D1:D2)'); number(runtime, 0, 4, 24);
  });
});

it("evaluates regression functions when optional middle arguments are explicitly omitted", async () => {
  await scenario(async (runtime, write) => {
    const fixtures = [
      ['=INDEX(LINEST({2;4;6;8},,FALSE),1,1)', 2],
      ['=INDEX(LOGEST({2;4;8;16},,FALSE),1,2)', 1],
      ['=INDEX(TREND({2;4;6;8},,{5;6}),2,1)', 12],
      ['=INDEX(GROWTH({2;4;8;16},,{5;6}),2,1)', 64],
    ] as const;
    for (const [col, [input]] of fixtures.entries()) await write(0, col, input);
    for (const [col, [, expected]] of fixtures.entries()) number(runtime, 0, col, expected);
  });
});

it("pairs PROB x_range and prob_range entries by shared cell position", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1"); await write(1, 0, "2"); await write(3, 0, "4");
    await write(0, 1, "0.2"); await write(2, 1, "0.3"); await write(3, 1, "0.5");
    await write(0, 3, "=PROB(A1:A4,B1:B4,2,4)");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toMatchObject({kind: "error", type: "#NUM!"});
    await write(1, 1, "0.3"); number(runtime, 0, 3, 0.8, true);
  });
});

it("evaluates AGGREGATE with ignore-errors behavior", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1"); await write(1, 0, "=NA()"); await write(2, 0, "3");
    await write(0, 1, "=AGGREGATE(9,6,A1:A3)"); await write(1, 1, "=AGGREGATE(9,4,A1:A3)");
    number(runtime, 0, 1, 4);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toMatchObject({kind: "error", type: "#N/A"});
  });
});

it("evaluates every AGGREGATE function code", async () => {
  await scenario(async (runtime, write) => {
    for (const [row, input] of ["1", "2", "2", "4", "5", "", "hello"].entries()) await write(row, 0, input);
    const fixtures = [[1, 2.8], [2, 5], [3, 6], [4, 5], [5, 1], [6, 80], [7, Math.sqrt(2.7)], [8, Math.sqrt(2.16)],
      [9, 14], [10, 2.7], [11, 2.16], [12, 2], [13, 2], [14, 4, 2], [15, 2, 2], [16, 4, 0.75], [17, 4, 3], [18, 4.5, 0.75], [19, 4.5, 3]] as const;
    for (const [row, [code, , extra]] of fixtures.entries()) await write(row, 1, `=AGGREGATE(${code},6,A1:A7${extra === undefined ? "" : `,${extra}`})`);
    for (const [row, [, expected]] of fixtures.entries()) number(runtime, row, 1, expected, true);
  });
});

it("evaluates every SUBTOTAL function code and 100-series variant", async () => {
  await scenario(async (runtime, write) => {
    for (const [row, input] of ["1", "2", "3", "", "hello"].entries()) await write(row, 0, input);
    const fixtures = [[1, 2], [2, 3], [3, 4], [4, 3], [5, 1], [6, 6], [7, 1], [8, Math.sqrt(2 / 3)], [9, 6], [10, 1], [11, 2 / 3]] as const;
    for (const [row, [code]] of fixtures.entries()) {
      await write(row, 1, `=SUBTOTAL(${code},A1:A5)`); await write(row, 2, `=SUBTOTAL(${code + 100},A1:A5)`);
    }
    for (const [row, [, expected]] of fixtures.entries()) {number(runtime, row, 1, expected, true); number(runtime, row, 2, expected, true);}
  });
});

it("recalculates SUBTOTAL and AGGREGATE when rows are hidden or filtered", async () => {
  await scenario(async (runtime, write, commit) => {
    for (const [row, input] of ["1", "2", "3", "4"].entries()) await write(row, 0, input);
    for (const [row, input] of ["=SUBTOTAL(9,A1:A4)", "=SUBTOTAL(109,A1:A4)", "=AGGREGATE(9,5,A1:A4)", "=AGGREGATE(9,4,A1:A4)"].entries()) await write(row, 1, input);
    await write(0, 2, "=SUBTOTAL(10,A1:A4)"); await write(1, 2, "=SUBTOTAL(110,A1:A4)");
    const check = (sums: number[], variances: number[]) => {
      sums.forEach((expected, row) => number(runtime, row, 1, expected));
      variances.forEach((expected, row) => number(runtime, row, 2, expected, true));
    };
    check([10, 10, 10, 10], [5 / 3, 5 / 3]);
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
    check([10, 8, 8, 10], [5 / 3, 7 / 3]);
    // Replace the unowned legacy filtered-row setter with a durable criterion.
    await commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, hasHeaders: false,
      criteria: {0: {type: "notEquals", value: 3}}});
    check([7, 7, 7, 10], [7 / 3, 7 / 3]);
    await write(2, 2, "=AGGREGATE(15,5,A1:A4,2)"); number(runtime, 2, 2, 2);
  });
});

function number(runtime: WorkbookRuntime, row: number, col: number, expected: number, approximate = false) {
  const value = runtime.snapshot().cell(sheetId, {row, col})?.value;
  if (!approximate) {expect(value).toEqual({kind: "number", value: expected}); return;}
  expect(value).toMatchObject({kind: "number"});
  if (!value || typeof value !== "object" || value.kind !== "number") throw new Error("Expected numeric formula result");
  expect(value.value).toBeCloseTo(expected, 10);
}

async function scenario(run: (runtime: WorkbookRuntime, write: Write, commit: (command: WorkbookCommand) => Promise<void>) => Promise<void>, settings?: WorkbookRuntimeOptions["settings"]) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings, formulaFunctionPacks: fullPreset}, () => {});
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(["committed", "unchanged"]).toContain(result.status);
    if (result.status === "committed") {
      const after = runtime.snapshot().document();
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    } else expect(runtime.snapshot()).toBe(before);
    const document = runtime.snapshot().document(), loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {formulaFunctionPacks: fullPreset}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected statistical workbook reload");
    try {expect(loaded.runtime.snapshot().document()).toEqual(document);}
    finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, (row, col, input) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]}), commit);}
  finally {runtime.dispose();}
}
