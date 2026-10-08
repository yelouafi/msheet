import {afterAll, bench, describe, expect} from "vitest";
import {createWorkbookRuntime, type WorkbookRuntime} from "../src/index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";

type Fixture = {id: string; name: string; writes: {row: number; col: number; input: string}[]};
const runtimes: WorkbookRuntime[] = [];
const scenarios: {id: string; runtime: WorkbookRuntime; sheetId: string}[] = [];
const failures: unknown[] = [];

const FORECAST_SERIES_LENGTH = 120;
const FORECAST_FORMULA_COUNT = 8;
const MAP_ROWS = 200;
const MAP_COLS = 20;
const SCAN_ROWS = 200;
const SCAN_COLS = 20;
const SORT_ROWS = 5_000;
const UNIQUE_ROWS = 5_000;
const UNIQUE_CARDINALITY = 250;
const MMULT_SIZE = 30;
const MINVERSE_SIZE = 20;
const IRR_PERIODS = 240;
const XIRR_POINTS = 120;
const RANDARRAY_ROWS = 30;
const RANDARRAY_COLS = 20;
const RANDARRAY_FORMULA_ROWS = 2;
const RANDARRAY_FORMULA_COLS = 3;
const RANDARRAY_ROW_GAP = 2;
const RANDARRAY_COL_GAP = 2;

let sink = 0;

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

function excelSerial(date: Date): number {
  const base = Date.UTC(1899, 11, 30);
  return Math.round((Date.UTC(
    date.getUTCFullYear(),
    date.getUTCMonth(),
    date.getUTCDate(),
  ) - base) / 86_400_000);
}

function forecastSeriesValue(index: number): number {
  const season = Math.sin((2 * Math.PI * (index % 12)) / 12) * 8;
  const trend = 100 + index * 0.45;
  const wobble = ((index % 5) - 2) * 0.35;
  return Number((trend + season + wobble).toFixed(6));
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

function sortKey(row: number): number {
  return (row * 37) % SORT_ROWS;
}

function mmultLeftValue(row: number, col: number): number {
  return ((row * 7 + col * 11) % 9) - 4;
}

function mmultRightValue(row: number, col: number): number {
  return ((row * 13 + col * 5) % 7) - 3;
}

function minverseValue(row: number, col: number): number {
  if (row === col) {
    return 30 + row;
  }
  return ((row * 5 + col * 7) % 5) - 2;
}

function irrCashflow(index: number): number {
  if (index === 0) {
    return -50_000;
  }
  return 320 + ((index * 13) % 180) + ((index % 12) * 8);
}

function xirrCashflow(index: number): number {
  if (index === 0) {
    return -75_000;
  }
  return 900 + ((index * 17) % 220) + ((index % 12) * 15);
}

function xirrDate(index: number): number {
  const date = new Date(Date.UTC(2020, 0, 1));
  for (let i = 1; i <= index; i++) {
    date.setUTCDate(date.getUTCDate() + 28 + (i % 5) * 3);
  }
  return excelSerial(date);
}

async function createForecastEtsFamilyScenario() {
  const sheet = createSheet("sheet_ets", "ETS");
  const timeRange = rangeRef(0, 0, FORECAST_SERIES_LENGTH, 1);
  const valueRange = rangeRef(0, 1, FORECAST_SERIES_LENGTH, 1);

  for (let index = 0; index < FORECAST_SERIES_LENGTH; index++) {
    setNumberCell(sheet, index, 0, index + 1);
    setNumberCell(sheet, index, 1, forecastSeriesValue(index));
  }

  const formulas = [
    `=FORECAST.ETS(${FORECAST_SERIES_LENGTH + 1},${valueRange},${timeRange},1,1,0)`,
    `=FORECAST.ETS.CONFINT(${FORECAST_SERIES_LENGTH + 1},${valueRange},${timeRange},0.95,1,1,0)`,
    `=FORECAST.ETS.SEASONALITY(${valueRange},${timeRange},1,0)`,
    `=FORECAST.ETS.STAT(${valueRange},${timeRange},1,1,1,0)`,
  ];

  for (let index = 0; index < FORECAST_FORMULA_COUNT; index++) {
    setFormulaCell(sheet, index, 3, formulas[index % formulas.length]!);
  }

  const scenario = await createBenchmarkRuntime(
    sheet,
    FORECAST_SERIES_LENGTH + 8,
    8,
  );

  let useHighValue = false;

  return {
    async run() {
      useHighValue = !useHighValue;
      const row = Math.floor(FORECAST_SERIES_LENGTH / 2);
      const nextValue = forecastSeriesValue(row) + (useHighValue ? 0.6 : -0.6);
      await writeCell(scenario.runtime, scenario.sheetId, row, 1, String(nextValue));
      sink += readNumericCell(
        scenario.runtime,
        scenario.sheetId,
        FORECAST_FORMULA_COUNT - 1,
        3,
      );
    },
  };
}

async function createMapScenario() {
  const sheet = createSheet("sheet_map", "MAP");
  const leftStartCol = 0;
  const rightStartCol = MAP_COLS + 2;
  const outputStartCol = rightStartCol + MAP_COLS + 2;
  const leftRange = rangeRef(0, leftStartCol, MAP_ROWS, MAP_COLS);
  const rightRange = rangeRef(0, rightStartCol, MAP_ROWS, MAP_COLS);

  for (let row = 0; row < MAP_ROWS; row++) {
    for (let col = 0; col < MAP_COLS; col++) {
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

  const scenario = await createBenchmarkRuntime(sheet, MAP_ROWS + 2, outputStartCol + MAP_COLS + 2);
  let useHighValue = false;

  return {
    async run() {
      useHighValue = !useHighValue;
      const row = Math.floor(MAP_ROWS / 2);
      const col = Math.floor(MAP_COLS / 2);
      const nextValue = mapLeftValue(row, col) + (useHighValue ? 1 : -1);
      await writeCell(scenario.runtime, scenario.sheetId, row, leftStartCol + col, String(nextValue));
      sink += readNumericCell(
        scenario.runtime,
        scenario.sheetId,
        MAP_ROWS - 1,
        outputStartCol + MAP_COLS - 1,
      );
    },
  };
}

async function createScanScenario() {
  const sheet = createSheet("sheet_scan", "SCAN");
  const sourceStartCol = 0;
  const outputStartCol = SCAN_COLS + 2;
  const sourceRange = rangeRef(0, sourceStartCol, SCAN_ROWS, SCAN_COLS);

  for (let row = 0; row < SCAN_ROWS; row++) {
    for (let col = 0; col < SCAN_COLS; col++) {
      setNumberCell(sheet, row, sourceStartCol + col, scanValue(row, col));
    }
  }

  setFormulaCell(
    sheet,
    0,
    outputStartCol,
    `=SCAN(0,${sourceRange},LAMBDA(a,b,a+b^2))`,
  );

  const scenario = await createBenchmarkRuntime(
    sheet,
    SCAN_ROWS + 2,
    outputStartCol + SCAN_COLS + 2,
  );
  let useHighValue = false;

  return {
    async run() {
      useHighValue = !useHighValue;
      const row = Math.floor(SCAN_ROWS / 2);
      const col = Math.floor(SCAN_COLS / 2);
      const nextValue = scanValue(row, col) + (useHighValue ? 1 : -1);
      await writeCell(scenario.runtime, scenario.sheetId, row, sourceStartCol + col, String(nextValue));
      sink += readNumericCell(
        scenario.runtime,
        scenario.sheetId,
        SCAN_ROWS - 1,
        outputStartCol + SCAN_COLS - 1,
      );
    },
  };
}

async function createSortByScenario() {
  const sheet = createSheet("sheet_sort", "SORTBY");
  const sourceRange = rangeRef(0, 0, SORT_ROWS, 2);
  const sortKeyRange = rangeRef(0, 1, SORT_ROWS, 1);
  const tieBreakerRange = rangeRef(0, 0, SORT_ROWS, 1);
  const outputStartCol = 3;

  for (let row = 0; row < SORT_ROWS; row++) {
    setNumberCell(sheet, row, 0, sortValue(row));
    setNumberCell(sheet, row, 1, sortKey(row));
  }

  setFormulaCell(
    sheet,
    0,
    outputStartCol,
    `=SORTBY(${sourceRange},${sortKeyRange},1,${tieBreakerRange},-1)`,
  );

  const scenario = await createBenchmarkRuntime(sheet, SORT_ROWS + 2, outputStartCol + 4);
  let useHighValue = false;

  return {
    async run() {
      useHighValue = !useHighValue;
      const row = Math.floor(SORT_ROWS / 2);
      const nextKey = sortKey(row) + (useHighValue ? SORT_ROWS : -SORT_ROWS);
      await writeCell(scenario.runtime, scenario.sheetId, row, 1, String(nextKey));
      sink += readNumericCell(
        scenario.runtime,
        scenario.sheetId,
        SORT_ROWS - 1,
        outputStartCol + 1,
      );
    },
  };
}

async function createUniqueScenario() {
  const sheet = createSheet("sheet_unique", "UNIQUE");
  const outputStartCol = 2;

  for (let row = 0; row < UNIQUE_ROWS; row++) {
    setNumberCell(sheet, row, 0, row % UNIQUE_CARDINALITY);
  }

  setFormulaCell(sheet, 0, outputStartCol, `=UNIQUE(${rangeRef(0, 0, UNIQUE_ROWS, 1)})`);

  const scenario = await createBenchmarkRuntime(sheet, UNIQUE_ROWS + 2, outputStartCol + 3);
  let useSecondValue = false;

  return {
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
        UNIQUE_CARDINALITY - 1,
        outputStartCol,
      );
    },
  };
}

async function createMmultScenario() {
  const sheet = createSheet("sheet_mmult", "MMULT");
  const leftStartCol = 0;
  const rightStartCol = MMULT_SIZE + 1;
  const outputStartCol = rightStartCol + MMULT_SIZE + 1;
  const leftRange = rangeRef(0, leftStartCol, MMULT_SIZE, MMULT_SIZE);
  const rightRange = rangeRef(0, rightStartCol, MMULT_SIZE, MMULT_SIZE);

  for (let row = 0; row < MMULT_SIZE; row++) {
    for (let col = 0; col < MMULT_SIZE; col++) {
      setNumberCell(sheet, row, leftStartCol + col, mmultLeftValue(row, col));
      setNumberCell(sheet, row, rightStartCol + col, mmultRightValue(row, col));
    }
  }

  setFormulaCell(sheet, 0, outputStartCol, `=MMULT(${leftRange},${rightRange})`);

  const scenario = await createBenchmarkRuntime(
    sheet,
    MMULT_SIZE + 2,
    outputStartCol + MMULT_SIZE + 2,
  );
  let useHighValue = false;

  return {
    async run() {
      useHighValue = !useHighValue;
      const nextValue = mmultLeftValue(0, 0) + (useHighValue ? 1 : -1);
      await writeCell(scenario.runtime, scenario.sheetId, 0, leftStartCol, String(nextValue));
      sink += readNumericCell(
        scenario.runtime,
        scenario.sheetId,
        MMULT_SIZE - 1,
        outputStartCol + MMULT_SIZE - 1,
      );
    },
  };
}

async function createMinverseScenario() {
  const sheet = createSheet("sheet_minverse", "MINVERSE");
  const sourceStartCol = 0;
  const outputStartCol = MINVERSE_SIZE + 2;
  const sourceRange = rangeRef(0, sourceStartCol, MINVERSE_SIZE, MINVERSE_SIZE);

  for (let row = 0; row < MINVERSE_SIZE; row++) {
    for (let col = 0; col < MINVERSE_SIZE; col++) {
      setNumberCell(sheet, row, sourceStartCol + col, minverseValue(row, col));
    }
  }

  setFormulaCell(sheet, 0, outputStartCol, `=MINVERSE(${sourceRange})`);

  const scenario = await createBenchmarkRuntime(
    sheet,
    MINVERSE_SIZE + 2,
    outputStartCol + MINVERSE_SIZE + 2,
  );
  let useHighValue = false;

  return {
    async run() {
      useHighValue = !useHighValue;
      const nextValue = minverseValue(0, 0) + (useHighValue ? 0.5 : -0.5);
      await writeCell(scenario.runtime, scenario.sheetId, 0, sourceStartCol, String(nextValue));
      sink += readNumericCell(
        scenario.runtime,
        scenario.sheetId,
        MINVERSE_SIZE - 1,
        outputStartCol + MINVERSE_SIZE - 1,
      );
    },
  };
}

async function createIrrScenario(guess = 0.1) {
  const sheet = createSheet(guess === 0.1 ? "sheet_irr" : "sheet_irr_solved", "IRR");
  const outputCol = 2;

  for (let row = 0; row < IRR_PERIODS; row++) {
    setNumberCell(sheet, row, 0, irrCashflow(row));
  }

  setFormulaCell(sheet, 0, outputCol, `=IRR(${rangeRef(0, 0, IRR_PERIODS, 1)},${guess})`);

  const scenario = await createBenchmarkRuntime(sheet, IRR_PERIODS + 2, outputCol + 2);
  let useHighValue = false;

  return {
    async run() {
      useHighValue = !useHighValue;
      const row = Math.floor(IRR_PERIODS / 2);
      const nextValue = irrCashflow(row) + (useHighValue ? 60 : -60);
      await writeCell(scenario.runtime, scenario.sheetId, row, 0, String(nextValue));
      if (guess === 0.1) {checkIrrNonConvergence(scenario); sink++;}
      else sink += readNumericCell(scenario.runtime, scenario.sheetId, 0, outputCol);
    },
  };
}

async function createXirrScenario() {
  const sheet = createSheet("sheet_xirr", "XIRR");
  const outputCol = 3;

  for (let row = 0; row < XIRR_POINTS; row++) {
    setNumberCell(sheet, row, 0, xirrCashflow(row));
    setNumberCell(sheet, row, 1, xirrDate(row));
  }

  setFormulaCell(
    sheet,
    0,
    outputCol,
    `=XIRR(${rangeRef(0, 0, XIRR_POINTS, 1)},${rangeRef(0, 1, XIRR_POINTS, 1)},0.1)`,
  );

  const scenario = await createBenchmarkRuntime(sheet, XIRR_POINTS + 2, outputCol + 2);
  let useHighValue = false;

  return {
    async run() {
      useHighValue = !useHighValue;
      const row = Math.floor(XIRR_POINTS / 3);
      const nextValue = xirrCashflow(row) + (useHighValue ? 75 : -75);
      await writeCell(scenario.runtime, scenario.sheetId, row, 0, String(nextValue));
      sink += readNumericCell(scenario.runtime, scenario.sheetId, 0, outputCol);
    },
  };
}

async function createRandarrayScenario() {
  const sheet = createSheet("sheet_randarray", "RANDARRAY");
  const anchorStartRow = 0;
  const anchorStartCol = 1;
  const rowStride = RANDARRAY_ROWS + RANDARRAY_ROW_GAP;
  const colStride = RANDARRAY_COLS + RANDARRAY_COL_GAP;

  setNumberCell(sheet, 0, 0, 0);

  for (let rowIndex = 0; rowIndex < RANDARRAY_FORMULA_ROWS; rowIndex++) {
    for (let colIndex = 0; colIndex < RANDARRAY_FORMULA_COLS; colIndex++) {
      const anchorRow = anchorStartRow + rowIndex * rowStride;
      const anchorCol = anchorStartCol + colIndex * colStride;
      setFormulaCell(sheet, anchorRow, anchorCol, `=RANDARRAY(${RANDARRAY_ROWS},${RANDARRAY_COLS})`);
    }
  }

  const lastAnchorRow = anchorStartRow + (RANDARRAY_FORMULA_ROWS - 1) * rowStride;
  const lastAnchorCol = anchorStartCol + (RANDARRAY_FORMULA_COLS - 1) * colStride;
  const scenario = await createBenchmarkRuntime(
    sheet,
    lastAnchorRow + RANDARRAY_ROWS + 2,
    lastAnchorCol + RANDARRAY_COLS + 2,
  );
  let useHighValue = false;

  return {
    async run() {
      useHighValue = !useHighValue;
      await writeCell(scenario.runtime, scenario.sheetId, 0, 0, useHighValue ? "1" : "2");
      sink += readNumericCell(
        scenario.runtime,
        scenario.sheetId,
        lastAnchorRow + RANDARRAY_ROWS - 1,
        lastAnchorCol + RANDARRAY_COLS - 1,
      );
    },
  };
}

afterAll(() => {
  try {
    if (failures.length) throw new AggregateError(failures, "Measured hotspot failed");
    for (const scenario of scenarios) verifyScenario(scenario);
    expect(Number.isFinite(sink)).toBe(true);
  } finally {for (const runtime of runtimes) runtime.dispose();}
});

const forecastEtsFamily = await createForecastEtsFamilyScenario();
const mapSpill = await createMapScenario();
const scanSpill = await createScanScenario();
const sortByLargeRange = await createSortByScenario();
const uniqueLargeRange = await createUniqueScenario();
const mmultMedium = await createMmultScenario();
const minverseMedium = await createMinverseScenario();
const irrLongSeries = await createIrrScenario();
const irrSolvedSeries = await createIrrScenario(0.01);
const xirrIrregularSeries = await createXirrScenario();
const randarrayVolatile = await createRandarrayScenario();

for (const scenario of scenarios) verifyScenario(scenario);
// Check both alternating source states before timing; return toggles to their
// original initial state so the first measured edit still selects the high value.
for (let pass = 0; pass < 2; pass++) {
  for (const scenario of [forecastEtsFamily, mapSpill, scanSpill, sortByLargeRange,
    uniqueLargeRange, mmultMedium, minverseMedium, irrLongSeries, irrSolvedSeries,
    xirrIrregularSeries, randarrayVolatile]) await scenario.run();
  for (const scenario of scenarios) verifyScenario(scenario);
}

describe("formula hotspot benchmarks", () => {
  // These scenarios are tuned to expose scaling behavior while remaining
  // practical to run locally. Increase the size constants above to push them.
  bench("FORECAST.ETS family on a 120-point series across 8 formulas", async () => {
    await runScenario(forecastEtsFamily);
  });

  bench("MAP over a 200x20 spill", async () => {
    await runScenario(mapSpill);
  });

  bench("SCAN over a 200x20 spill", async () => {
    await runScenario(scanSpill);
  });

  bench("SORTBY over 5k rows with two sort keys", async () => {
    await runScenario(sortByLargeRange);
  });

  bench("UNIQUE over 5k rows with 250 distinct values", async () => {
    await runScenario(uniqueLargeRange);
  });

  bench("MMULT on a 30x30 matrix product", async () => {
    await runScenario(mmultMedium);
  });

  bench("MINVERSE on a 20x20 diagonally dominant matrix", async () => {
    await runScenario(minverseMedium);
  });

  bench("IRR over 240 cashflow periods (original non-convergent guess)", async () => {
    await runScenario(irrLongSeries);
  });

  bench("IRR over 240 cashflow periods (numeric result, guess 0.01)", async () => {
    await runScenario(irrSolvedSeries);
  });

  bench("XIRR over 120 irregular cashflows", async () => {
    await runScenario(xirrIrregularSeries);
  });

  bench("RANDARRAY volatile recalc across 6 spill formulas", async () => {
    await runScenario(randarrayVolatile);
  });
});

// Independent checks stay outside timing; never accept absent spill cells or errors.
function verifyScenario({id, runtime, sheetId}: typeof scenarios[number]) {
  const n = (row: number, col: number) => readNumericCell(runtime, sheetId, row, col);
  switch (id) {
    case "sheet_ets":
      for (let row = 0; row < FORECAST_FORMULA_COUNT; row++) {
        const value = n(row, 3);
        expect(value).toBe(n(row % 4, 3));
        if (row % 4 === 1) expect(value).toBeGreaterThanOrEqual(0);
        if (row % 4 === 2) {
          expect(Number.isInteger(value)).toBe(true);
          expect(value).toBeGreaterThanOrEqual(0); // Zero means no detected seasonality.
          expect(value).toBeLessThanOrEqual(FORECAST_SERIES_LENGTH / 2);
        }
        if (row % 4 === 3) {
          expect(value).toBeGreaterThanOrEqual(0);
          expect(value).toBeLessThanOrEqual(1);
        }
      }
      break;
    case "sheet_map":
      for (let row = 0; row < MAP_ROWS; row++) for (let col = 0; col < MAP_COLS; col++) {
        const a = n(row, col), b = n(row, MAP_COLS + 2 + col);
        expect(n(row, 2 * MAP_COLS + 4 + col)).toBeCloseTo(a * b + b / 3, 9);
      }
      break;
    case "sheet_scan": {
      let sum = 0;
      for (let row = 0; row < SCAN_ROWS; row++) for (let col = 0; col < SCAN_COLS; col++) {
        sum += n(row, col) ** 2;
        expect(n(row, SCAN_COLS + 2 + col)).toBe(sum);
      }
      break;
    }
    case "sheet_sort": {
      const sorted = Array.from({length: SORT_ROWS}, (_, row) => [n(row, 0), n(row, 1)] as const)
        .sort((a, b) => a[1] - b[1] || b[0] - a[0]);
      sorted.forEach((pair, row) => expect([n(row, 3), n(row, 4)]).toEqual(pair));
      break;
    }
    case "sheet_unique": {
      const unique = [...new Set(Array.from({length: UNIQUE_ROWS}, (_, row) => n(row, 0)))];
      expect(unique.length).toBe(UNIQUE_CARDINALITY);
      unique.forEach((value, row) => expect(n(row, 2)).toBe(value));
      expect(runtime.snapshot().cell(sheetId, {row: unique.length, col: 2})).toBeUndefined();
      break;
    }
    case "sheet_mmult":
      for (let row = 0; row < MMULT_SIZE; row++) for (let col = 0; col < MMULT_SIZE; col++) {
        let sum = 0;
        for (let k = 0; k < MMULT_SIZE; k++) sum += n(row, k) * n(k, MMULT_SIZE + 1 + col);
        expect(n(row, 2 * MMULT_SIZE + 2 + col)).toBe(sum);
      }
      break;
    case "sheet_minverse":
      for (let row = 0; row < MINVERSE_SIZE; row++) for (let col = 0; col < MINVERSE_SIZE; col++) {
        let product = 0;
        for (let k = 0; k < MINVERSE_SIZE; k++) product += n(row, k) * n(k, MINVERSE_SIZE + 2 + col);
        expect(product).toBeCloseTo(row === col ? 1 : 0, 9);
      }
      break;
    case "sheet_irr":
      checkIrrNonConvergence({runtime, sheetId});
      break;
    case "sheet_irr_solved":
    case "sheet_xirr": {
      const irregular = id === "sheet_xirr", rate = n(0, irregular ? 3 : 2);
      expect(rate).toBeGreaterThan(-1);
      let residual = 0, scale = 0;
      for (let row = 0; row < (irregular ? XIRR_POINTS : IRR_PERIODS); row++) {
        const exponent = irregular ? (n(row, 1) - n(0, 1)) / 365 : row;
        const discounted = n(row, 0) / (1 + rate) ** exponent;
        residual += discounted; scale += Math.abs(discounted);
      }
      expect(Math.abs(residual) / scale).toBeLessThan(1e-7);
      break;
    }
    case "sheet_randarray":
      for (let ar = 0; ar < RANDARRAY_FORMULA_ROWS; ar++) for (let ac = 0; ac < RANDARRAY_FORMULA_COLS; ac++) {
        for (let row = 0; row < RANDARRAY_ROWS; row++) for (let col = 0; col < RANDARRAY_COLS; col++) {
          const value = n(ar * (RANDARRAY_ROWS + RANDARRAY_ROW_GAP) + row, 1 + ac * (RANDARRAY_COLS + RANDARRAY_COL_GAP) + col);
          expect(value).toBeGreaterThanOrEqual(0);
          expect(value).toBeLessThan(1);
        }
      }
      break;
    default: throw Error(`Unverified scenario: ${id}`);
  }
}

function checkIrrNonConvergence({runtime, sheetId}: {runtime: WorkbookRuntime; sheetId: string}) {
  const value = runtime.snapshot().cell(sheetId, {row: 0, col: 2})?.value;
  if (typeof value !== "object" || value?.kind !== "error" || value.type !== "#NUM!")
    throw Error(`Expected the original IRR guess to fail convergence: ${JSON.stringify(value)}`);
}
