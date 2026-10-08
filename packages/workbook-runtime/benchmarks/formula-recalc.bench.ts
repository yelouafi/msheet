import {afterAll, bench, describe, expect} from "vitest";
import {createWorkbookRuntime, type WorkbookRuntime} from "../src/index";

const FANOUT_FORMULA_COUNT = 512;
const CHAIN_FORMULA_COUNT = 512;
const sheetId = "sheet-1";
let sink = 0;

function value(runtime: WorkbookRuntime, row: number): number {
  const cell = runtime.snapshot().cell(sheetId, {row, col: 0});
  if (typeof cell?.value !== "object" || cell.value?.kind !== "number") throw Error(`Expected numeric A${row + 1}`);
  return cell.value.value;
}

async function createBenchmarkRuntime(count: number, formula: (row: number) => string) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, error => {throw error;});
  try {
    // Preserve the original 20-by-10 starting grid while authoring every formula
    // through normal growth, instead of loading an invalid undersized document.
    const result = await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "1"},
      ...Array.from({length: count}, (_, index) => ({row: index + 1, col: 0, input: formula(index + 1)})),
    ]});
    expect(result.status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).rows).toBe(count + 1);
    for (let row = 0; row <= count; row++) expect(value(runtime, row)).toBe(row + 1);
    return runtime;
  } catch (error) {runtime.dispose(); throw error;}
}

const fanout = await createBenchmarkRuntime(FANOUT_FORMULA_COUNT, row => `=A1+${row}`);
const chain = await createBenchmarkRuntime(CHAIN_FORMULA_COUNT, row => `=A${row}+1`);
const chainEditRow = Math.floor(CHAIN_FORMULA_COUNT / 2);
let nextFanoutValue = 2;
let useParenthesizedChainEdit = false;
let firstChainEdit = true;
afterAll(() => {
  try {
    const source = value(fanout, 0);
    for (let row = 1; row <= FANOUT_FORMULA_COUNT; row++) expect(value(fanout, row)).toBe(source + row);
    for (let row = 0; row <= CHAIN_FORMULA_COUNT; row++) expect(value(chain, row)).toBe(row + 1);
    expect(sink).toBeGreaterThan(0);
  } finally {fanout.dispose(); chain.dispose();}
});

describe("formula recalc benchmarks", () => {
  bench("source edit through 512-formula fanout", async () => {
    const input = nextFanoutValue;
    const result = await fanout.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: String(input)}]});
    if (result.status !== "committed") throw Error(`Fanout edit: ${result.status}`);
    nextFanoutValue = input === 97 ? 2 : input + 1;
    const actual = value(fanout, FANOUT_FORMULA_COUNT);
    if (actual !== input + FANOUT_FORMULA_COUNT) throw Error("Incorrect fanout result");
    sink += actual;
  });

  bench("mid-chain formula edit through 512-formula dependency chain", async () => {
    const input = useParenthesizedChainEdit ? `=(A${chainEditRow})+1` : `=A${chainEditRow}+1`;
    const result = await chain.execute({kind: "cells.write", sheetId, writes: [{row: chainEditRow, col: 0, input}]});
    // The first original iteration rewrites the initial formula unchanged.
    if (result.status !== (firstChainEdit ? "unchanged" : "committed")) throw Error(`Chain edit: ${result.status}`);
    firstChainEdit = false;
    if (chain.snapshot().cell(sheetId, {row: chainEditRow, col: 0})?.input !== input) throw Error("Incorrect chain formula");
    useParenthesizedChainEdit = !useParenthesizedChainEdit;
    const actual = value(chain, CHAIN_FORMULA_COUNT);
    if (actual !== CHAIN_FORMULA_COUNT + 1) throw Error("Incorrect chain result");
    sink += actual;
  });
});
