import {afterAll, bench, describe, expect} from "vitest";
import {createWorkbookRuntime, type WorkbookRuntime} from "../src/index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";

// This Node-only benchmark needs no Node globals in the headless package config.
declare const process: {version: string; execPath: string; stdout: {write(text: string): unknown}};
process.stdout.write(`Benchmark environment ${JSON.stringify({node: process.version, executable: process.execPath})}\n`);

type Fixture = {id: string; name: string; writes: {row: number; col: number; input: string}[]};
const runtimes: WorkbookRuntime[] = [];
const scenarios: {id: string; runtime: WorkbookRuntime; sheetId: string}[] = [];
const failures: unknown[] = [];

const MAP_SWEEP_SIZES = [
  { rows: 100, cols: 10 },
  { rows: 200, cols: 20 },
  { rows: 400, cols: 40 },
] as const;

const SCAN_SWEEP_SIZES = [
  { rows: 100, cols: 10 },
  { rows: 200, cols: 20 },
  { rows: 400, cols: 40 },
] as const;

const SORTBY_SWEEP_ROWS = [1_000, 5_000, 10_000] as const;
const UNIQUE_SWEEP_ROWS = [1_000, 5_000, 10_000] as const;
const UNIQUE_DUPLICATE_FACTOR = 20;

let sink = 0;

type BenchScenario = {
  label: string;
  run: () => Promise<void>;
};

function createSheet(id: string, name: string): Fixture {return {id, name, writes: []};}

async function createBenchmarkRuntime(sheet: Fixture, rows: number, cols: number) {
  const runtime = createWorkbookRuntime({rows, cols, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  runtimes.push(runtime);
  const sheetId = "sheet-1";
  const seeded = await runtime.execute({kind: "cells.write", sheetId, writes: sheet.writes});
  expect(seeded.status).toBe("committed");
  expect(runtime.snapshot().sheet(sheetId).rows).toBe(rows);
  expect(runtime.snapshot().sheet(sheetId).columns).toBe(cols);
  const scenario = {id: sheet.id, runtime, sheetId};
  scenarios.push(scenario);
  return scenario;
}

function setNumberCell(sheet: Fixture, row: number, col: number, value: number): void {
  sheet.writes.push({row, col, input: String(value)});
}

function setFormulaCell(sheet: Fixture, row: number, col: number, input: string): void {
  sheet.writes.push({row, col, input});
}

async function writeCell(runtime: WorkbookRuntime, sheetId: string, row: number, col: number, input: string) {
  const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]});
  if (result.status !== "committed") throw Error(`Expected committed edit, got ${result.status}`);
  // Numeric input text is canonicalized by the runtime. Verify its value.
  if (readNumericCell(runtime, sheetId, row, col) !== Number(input)) throw Error("Incorrect edited value");
}

async function runScenario(scenario: {run(): Promise<void>}) {
  try {await scenario.run();} catch (error) {failures.push(error); throw error;}
}

function columnLabel(col: number): string {
  let label = "";
  let value = col + 1;
  while (value > 0) {
    const remainder = (value - 1) % 26;
    label = String.fromCharCode(65 + remainder) + label;
    value = Math.floor((value - 1) / 26);
  }
  return label;
}

function a1(row: number, col: number): string {
  return `${columnLabel(col)}${row + 1}`;
}

function rangeRef(startRow: number, startCol: number, height: number, width: number): string {
  return `${a1(startRow, startCol)}:${a1(startRow + height - 1, startCol + width - 1)}`;
}

function readNumericCell(runtime: WorkbookRuntime, sheetId: string, row: number, col: number): number {
  const value = runtime.snapshot().cell(sheetId, {row, col})?.value;
  if (typeof value !== "object" || value?.kind !== "number" || !Number.isFinite(value.value)) throw Error(`Expected numeric ${a1(row,col)}: ${JSON.stringify(value)}`);
  return value.value;
}

function mapLeftValue(row: number, col: number): number {
  return ((row * 17 + col * 11) % 97) - 48;
}

function mapRightValue(row: number, col: number): number {
  return ((row * 13 + col * 7) % 89) - 44;
}

function scanValue(row: number, col: number): number {
  return ((row * 19 + col * 5) % 21) - 10;
}

function sortValue(row: number): number {
  return row + 1;
}

function sortKey(row: number, rowCount: number): number {
  return (row * 37) % rowCount;
}

async function createMapSweepScenario(rows: number, cols: number): Promise<BenchScenario> {
  const sheet = createSheet(`sheet_map_${rows}_${cols}`, `MAP_${rows}_${cols}`);
  const leftStartCol = 0;
  const rightStartCol = cols + 2;
  const outputStartCol = rightStartCol + cols + 2;
  const leftRange = rangeRef(0, leftStartCol, rows, cols);
  const rightRange = rangeRef(0, rightStartCol, rows, cols);

  for (let row = 0; row < rows; row++) {
    for (let col = 0; col < cols; col++) {
      setNumberCell(sheet, row, leftStartCol + col, mapLeftValue(row, col));
      setNumberCell(sheet, row, rightStartCol + col, mapRightValue(row, col));
    }
  }

  setFormulaCell(
    sheet,
    0,
    outputStartCol,
    `=MAP(${leftRange},${rightRange},LAMBDA(a,b,a*b+b/3))`,
  );

  const scenario = await createBenchmarkRuntime(sheet, rows + 2, outputStartCol + cols + 2);
  let useHighValue = false;

  return {
    label: `MAP over ${rows}x${cols} spill (${(rows * cols).toLocaleString()} cells)`,
    async run() {
      useHighValue = !useHighValue;
      const row = Math.floor(rows / 2);
      const col = Math.floor(cols / 2);
      const nextValue = mapLeftValue(row, col) + (useHighValue ? 1 : -1);
      await writeCell(scenario.runtime, scenario.sheetId, row, leftStartCol + col, String(nextValue));
      sink += readNumericCell(
        scenario.runtime,
        scenario.sheetId,
        rows - 1,
        outputStartCol + cols - 1,
      );
    },
  };
}

async function createScanSweepScenario(rows: number, cols: number): Promise<BenchScenario> {
  const sheet = createSheet(`sheet_scan_${rows}_${cols}`, `SCAN_${rows}_${cols}`);
  const sourceStartCol = 0;
  const outputStartCol = cols + 2;
  const sourceRange = rangeRef(0, sourceStartCol, rows, cols);

  for (let row = 0; row < rows; row++) {
    for (let col = 0; col < cols; col++) {
      setNumberCell(sheet, row, sourceStartCol + col, scanValue(row, col));
    }
  }

  setFormulaCell(
    sheet,
    0,
    outputStartCol,
    `=SCAN(0,${sourceRange},LAMBDA(a,b,a+b^2))`,
  );

  const scenario = await createBenchmarkRuntime(sheet, rows + 2, outputStartCol + cols + 2);
  let useHighValue = false;

  return {
    label: `SCAN over ${rows}x${cols} spill (${(rows * cols).toLocaleString()} cells)`,
    async run() {
      useHighValue = !useHighValue;
      const row = Math.floor(rows / 2);
      const col = Math.floor(cols / 2);
      const nextValue = scanValue(row, col) + (useHighValue ? 1 : -1);
      await writeCell(scenario.runtime, scenario.sheetId, row, sourceStartCol + col, String(nextValue));
      sink += readNumericCell(
        scenario.runtime,
        scenario.sheetId,
        rows - 1,
        outputStartCol + cols - 1,
      );
    },
  };
}

async function createSortBySweepScenario(rowCount: number): Promise<BenchScenario> {
  const sheet = createSheet(`sheet_sort_${rowCount}`, `SORTBY_${rowCount}`);
  const sourceRange = rangeRef(0, 0, rowCount, 2);
  const sortKeyRange = rangeRef(0, 1, rowCount, 1);
  const tieBreakerRange = rangeRef(0, 0, rowCount, 1);
  const outputStartCol = 3;

  for (let row = 0; row < rowCount; row++) {
    setNumberCell(sheet, row, 0, sortValue(row));
    setNumberCell(sheet, row, 1, sortKey(row, rowCount));
  }

  setFormulaCell(
    sheet,
    0,
    outputStartCol,
    `=SORTBY(${sourceRange},${sortKeyRange},1,${tieBreakerRange},-1)`,
  );

  const scenario = await createBenchmarkRuntime(sheet, rowCount + 2, outputStartCol + 4);
  let useHighValue = false;

  return {
    label: `SORTBY over ${rowCount.toLocaleString()} rows with two sort keys`,
    async run() {
      useHighValue = !useHighValue;
      const row = Math.floor(rowCount / 2);
      const nextKey = sortKey(row, rowCount) + (useHighValue ? rowCount : -rowCount);
      await writeCell(scenario.runtime, scenario.sheetId, row, 1, String(nextKey));
      sink += readNumericCell(
        scenario.runtime,
        scenario.sheetId,
        rowCount - 1,
        outputStartCol + 1,
      );
    },
  };
}

async function createUniqueSweepScenario(rowCount: number): Promise<BenchScenario> {
  const cardinality = Math.max(1, Math.floor(rowCount / UNIQUE_DUPLICATE_FACTOR));
  const sheet = createSheet(`sheet_unique_${rowCount}`, `UNIQUE_${rowCount}`);
  const outputStartCol = 2;

  for (let row = 0; row < rowCount; row++) {
    setNumberCell(sheet, row, 0, row % cardinality);
  }

  setFormulaCell(sheet, 0, outputStartCol, `=UNIQUE(${rangeRef(0, 0, rowCount, 1)})`);

  const scenario = await createBenchmarkRuntime(sheet, rowCount + 2, outputStartCol + 3);
  let useSecondValue = false;

  return {
    label: `UNIQUE over ${rowCount.toLocaleString()} rows with ${cardinality.toLocaleString()} distinct values`,
    async run() {
      useSecondValue = !useSecondValue;
      await writeCell(scenario.runtime,
        scenario.sheetId,
        0,
        0,
        useSecondValue ? "1" : "2",
      );
      sink += readNumericCell(
        scenario.runtime,
        scenario.sheetId,
        cardinality - 1,
        outputStartCol,
      );
    },
  };
}

afterAll(() => {
  try {
    if (failures.length) throw new AggregateError(failures, "Measured sweep failed");
    for (const scenario of scenarios) verifyScenario(scenario);
    expect(Number.isFinite(sink)).toBe(true);
  } finally {for (const runtime of runtimes) runtime.dispose();}
});

const benchmarks: BenchScenario[] = [];
for (const {rows, cols} of MAP_SWEEP_SIZES) benchmarks.push(await createMapSweepScenario(rows, cols));
for (const {rows, cols} of SCAN_SWEEP_SIZES) benchmarks.push(await createScanSweepScenario(rows, cols));
for (const rows of SORTBY_SWEEP_ROWS) benchmarks.push(await createSortBySweepScenario(rows));
for (const rows of UNIQUE_SWEEP_ROWS) benchmarks.push(await createUniqueSweepScenario(rows));
for (const scenario of scenarios) verifyScenario(scenario);
// Exercise and verify both edit states outside timing; preserve toggle order.
for (let pass = 0; pass < 2; pass++) {
  for (const scenario of benchmarks) await scenario.run();
  for (const scenario of scenarios) verifyScenario(scenario);
}

describe("formula hotspot scale sweeps", () => {
  for (const scenario of benchmarks) bench(scenario.label, async () => {
    await runScenario(scenario);
  });
});

function verifyScenario({id, runtime, sheetId}: typeof scenarios[number]) {
  const [, kind, rowText, colText] = id.split("_");
  const rows = Number(rowText), cols = Number(colText);
  const n = (row: number, col: number) => readNumericCell(runtime, sheetId, row, col);
  switch (kind) {
    case "map":
      for (let row = 0; row < rows; row++) for (let col = 0; col < cols; col++) {
        const a = n(row, col), b = n(row, cols + 2 + col);
        expect(n(row, 2 * cols + 4 + col)).toBeCloseTo(a * b + b / 3, 9);
      }
      break;
    case "scan": {
      let sum = 0;
      for (let row = 0; row < rows; row++) for (let col = 0; col < cols; col++) {
        sum += n(row, col) ** 2;
        expect(n(row, cols + 2 + col)).toBe(sum);
      }
      break;
    }
    case "sort": {
      const sorted = Array.from({length: rows}, (_, row) => [n(row, 0), n(row, 1)] as const)
        .sort((a, b) => a[1] - b[1] || b[0] - a[0]);
      sorted.forEach((pair, row) => expect([n(row, 3), n(row, 4)]).toEqual(pair));
      break;
    }
    case "unique": {
      const unique = [...new Set(Array.from({length: rows}, (_, row) => n(row, 0)))];
      expect(unique.length).toBe(Math.max(1, Math.floor(rows / UNIQUE_DUPLICATE_FACTOR)));
      unique.forEach((value, row) => expect(n(row, 2)).toBe(value));
      expect(runtime.snapshot().cell(sheetId, {row: unique.length, col: 2})).toBeUndefined();
      break;
    }
    default: throw Error(`Unverified sweep: ${id}`);
  }
}
