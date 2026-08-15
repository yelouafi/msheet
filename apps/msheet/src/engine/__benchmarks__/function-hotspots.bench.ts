import { bench, describe } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import type { Worksheet } from "@msheet/core/types";
import { cellKey } from "@msheet/core/cell-address";
import { numberBackend } from "@msheet/core/numeric";
import { unwrapCellValue } from "../../test-utils/cell-values";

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

function createSheet(id: string, name: string): Worksheet {
  return {
    id,
    name,
    cells: {},
    borderEdges: {},
    merges: {},
    columnWidths: {},
    rowHeights: {},
  };
}

function createBenchmarkEngine(
  sheet: Worksheet,
  rows: number,
  cols: number,
): { engine: SpreadsheetEngine; sheetId: string } {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows,
    cols,
  });

  engine.replaceDocument({
    sheets: { [sheet.id]: sheet },
    sheetOrder: [sheet.id],
    config: { rows, cols },
    namedRanges: {},
    tables: {},
  });

  return { engine, sheetId: sheet.id };
}

function setNumberCell(sheet: Worksheet, row: number, col: number, value: number): void {
  sheet.cells[cellKey(row, col)] = {
    input: String(value),
    value: numberBackend.fromNumber(value),
  };
}

function setFormulaCell(sheet: Worksheet, row: number, col: number, formula: string): void {
  sheet.cells[cellKey(row, col)] = {
    input: formula,
    value: null,
  };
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

function readNumericCell(
  engine: SpreadsheetEngine,
  sheetId: string,
  row: number,
  col: number,
): number {
  return Number(
    unwrapCellValue(engine.getCellData(sheetId, row, col)?.value ?? null) ?? 0,
  );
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

function createForecastEtsFamilyScenario() {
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

  const scenario = createBenchmarkEngine(
    sheet,
    FORECAST_SERIES_LENGTH + 8,
    8,
  );

  let useHighValue = false;

  return {
    run() {
      useHighValue = !useHighValue;
      const row = Math.floor(FORECAST_SERIES_LENGTH / 2);
      const nextValue = forecastSeriesValue(row) + (useHighValue ? 0.6 : -0.6);
      scenario.engine.setCellInput(scenario.sheetId, row, 1, String(nextValue));
      sink += readNumericCell(
        scenario.engine,
        scenario.sheetId,
        FORECAST_FORMULA_COUNT - 1,
        3,
      );
    },
  };
}

function createMapScenario() {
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

  const scenario = createBenchmarkEngine(sheet, MAP_ROWS + 2, outputStartCol + MAP_COLS + 2);
  let useHighValue = false;

  return {
    run() {
      useHighValue = !useHighValue;
      const row = Math.floor(MAP_ROWS / 2);
      const col = Math.floor(MAP_COLS / 2);
      const nextValue = mapLeftValue(row, col) + (useHighValue ? 1 : -1);
      scenario.engine.setCellInput(scenario.sheetId, row, leftStartCol + col, String(nextValue));
      sink += readNumericCell(
        scenario.engine,
        scenario.sheetId,
        MAP_ROWS - 1,
        outputStartCol + MAP_COLS - 1,
      );
    },
  };
}

function createScanScenario() {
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

  const scenario = createBenchmarkEngine(
    sheet,
    SCAN_ROWS + 2,
    outputStartCol + SCAN_COLS + 2,
  );
  let useHighValue = false;

  return {
    run() {
      useHighValue = !useHighValue;
      const row = Math.floor(SCAN_ROWS / 2);
      const col = Math.floor(SCAN_COLS / 2);
      const nextValue = scanValue(row, col) + (useHighValue ? 1 : -1);
      scenario.engine.setCellInput(scenario.sheetId, row, sourceStartCol + col, String(nextValue));
      sink += readNumericCell(
        scenario.engine,
        scenario.sheetId,
        SCAN_ROWS - 1,
        outputStartCol + SCAN_COLS - 1,
      );
    },
  };
}

function createSortByScenario() {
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

  const scenario = createBenchmarkEngine(sheet, SORT_ROWS + 2, outputStartCol + 4);
  let useHighValue = false;

  return {
    run() {
      useHighValue = !useHighValue;
      const row = Math.floor(SORT_ROWS / 2);
      const nextKey = sortKey(row) + (useHighValue ? SORT_ROWS : -SORT_ROWS);
      scenario.engine.setCellInput(scenario.sheetId, row, 1, String(nextKey));
      sink += readNumericCell(
        scenario.engine,
        scenario.sheetId,
        SORT_ROWS - 1,
        outputStartCol + 1,
      );
    },
  };
}

function createUniqueScenario() {
  const sheet = createSheet("sheet_unique", "UNIQUE");
  const outputStartCol = 2;

  for (let row = 0; row < UNIQUE_ROWS; row++) {
    setNumberCell(sheet, row, 0, row % UNIQUE_CARDINALITY);
  }

  setFormulaCell(sheet, 0, outputStartCol, `=UNIQUE(${rangeRef(0, 0, UNIQUE_ROWS, 1)})`);

  const scenario = createBenchmarkEngine(sheet, UNIQUE_ROWS + 2, outputStartCol + 3);
  let useSecondValue = false;

  return {
    run() {
      useSecondValue = !useSecondValue;
      scenario.engine.setCellInput(
        scenario.sheetId,
        0,
        0,
        useSecondValue ? "1" : "2",
      );
      sink += readNumericCell(
        scenario.engine,
        scenario.sheetId,
        UNIQUE_CARDINALITY - 1,
        outputStartCol,
      );
    },
  };
}

function createMmultScenario() {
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

  const scenario = createBenchmarkEngine(
    sheet,
    MMULT_SIZE + 2,
    outputStartCol + MMULT_SIZE + 2,
  );
  let useHighValue = false;

  return {
    run() {
      useHighValue = !useHighValue;
      const nextValue = mmultLeftValue(0, 0) + (useHighValue ? 1 : -1);
      scenario.engine.setCellInput(scenario.sheetId, 0, leftStartCol, String(nextValue));
      sink += readNumericCell(
        scenario.engine,
        scenario.sheetId,
        MMULT_SIZE - 1,
        outputStartCol + MMULT_SIZE - 1,
      );
    },
  };
}

function createMinverseScenario() {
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

  const scenario = createBenchmarkEngine(
    sheet,
    MINVERSE_SIZE + 2,
    outputStartCol + MINVERSE_SIZE + 2,
  );
  let useHighValue = false;

  return {
    run() {
      useHighValue = !useHighValue;
      const nextValue = minverseValue(0, 0) + (useHighValue ? 0.5 : -0.5);
      scenario.engine.setCellInput(scenario.sheetId, 0, sourceStartCol, String(nextValue));
      sink += readNumericCell(
        scenario.engine,
        scenario.sheetId,
        MINVERSE_SIZE - 1,
        outputStartCol + MINVERSE_SIZE - 1,
      );
    },
  };
}

function createIrrScenario() {
  const sheet = createSheet("sheet_irr", "IRR");
  const outputCol = 2;

  for (let row = 0; row < IRR_PERIODS; row++) {
    setNumberCell(sheet, row, 0, irrCashflow(row));
  }

  setFormulaCell(sheet, 0, outputCol, `=IRR(${rangeRef(0, 0, IRR_PERIODS, 1)},0.1)`);

  const scenario = createBenchmarkEngine(sheet, IRR_PERIODS + 2, outputCol + 2);
  let useHighValue = false;

  return {
    run() {
      useHighValue = !useHighValue;
      const row = Math.floor(IRR_PERIODS / 2);
      const nextValue = irrCashflow(row) + (useHighValue ? 60 : -60);
      scenario.engine.setCellInput(scenario.sheetId, row, 0, String(nextValue));
      sink += readNumericCell(scenario.engine, scenario.sheetId, 0, outputCol);
    },
  };
}

function createXirrScenario() {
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

  const scenario = createBenchmarkEngine(sheet, XIRR_POINTS + 2, outputCol + 2);
  let useHighValue = false;

  return {
    run() {
      useHighValue = !useHighValue;
      const row = Math.floor(XIRR_POINTS / 3);
      const nextValue = xirrCashflow(row) + (useHighValue ? 75 : -75);
      scenario.engine.setCellInput(scenario.sheetId, row, 0, String(nextValue));
      sink += readNumericCell(scenario.engine, scenario.sheetId, 0, outputCol);
    },
  };
}

function createRandarrayScenario() {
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
  const scenario = createBenchmarkEngine(
    sheet,
    lastAnchorRow + RANDARRAY_ROWS + 2,
    lastAnchorCol + RANDARRAY_COLS + 2,
  );
  let useHighValue = false;

  return {
    run() {
      useHighValue = !useHighValue;
      scenario.engine.setCellInput(scenario.sheetId, 0, 0, useHighValue ? "1" : "2");
      sink += readNumericCell(
        scenario.engine,
        scenario.sheetId,
        lastAnchorRow + RANDARRAY_ROWS - 1,
        lastAnchorCol + RANDARRAY_COLS - 1,
      );
    },
  };
}

const forecastEtsFamily = createForecastEtsFamilyScenario();
const mapSpill = createMapScenario();
const scanSpill = createScanScenario();
const sortByLargeRange = createSortByScenario();
const uniqueLargeRange = createUniqueScenario();
const mmultMedium = createMmultScenario();
const minverseMedium = createMinverseScenario();
const irrLongSeries = createIrrScenario();
const xirrIrregularSeries = createXirrScenario();
const randarrayVolatile = createRandarrayScenario();

describe("formula hotspot benchmarks", () => {
  // These scenarios are tuned to expose scaling behavior while remaining
  // practical to run locally. Increase the size constants above to push them.
  bench("FORECAST.ETS family on a 120-point series across 8 formulas", () => {
    forecastEtsFamily.run();
  });

  bench("MAP over a 200x20 spill", () => {
    mapSpill.run();
  });

  bench("SCAN over a 200x20 spill", () => {
    scanSpill.run();
  });

  bench("SORTBY over 5k rows with two sort keys", () => {
    sortByLargeRange.run();
  });

  bench("UNIQUE over 5k rows with 250 distinct values", () => {
    uniqueLargeRange.run();
  });

  bench("MMULT on a 30x30 matrix product", () => {
    mmultMedium.run();
  });

  bench("MINVERSE on a 20x20 diagonally dominant matrix", () => {
    minverseMedium.run();
  });

  bench("IRR over 240 cashflow periods", () => {
    irrLongSeries.run();
  });

  bench("XIRR over 120 irregular cashflows", () => {
    xirrIrregularSeries.run();
  });

  bench("RANDARRAY volatile recalc across 6 spill formulas", () => {
    randarrayVolatile.run();
  });
});
