import { bench, describe } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import type { Worksheet } from "@msheet/core/types";
import { cellKey } from "@msheet/core/cell-address";
import { numberBackend } from "@msheet/core/numeric";
import { unwrapCellValue } from "../../test-utils/cell-values";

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
  run: () => void;
};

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

function createMapSweepScenario(rows: number, cols: number): BenchScenario {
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

  const scenario = createBenchmarkEngine(sheet, rows + 2, outputStartCol + cols + 2);
  let useHighValue = false;

  return {
    label: `MAP over ${rows}x${cols} spill (${(rows * cols).toLocaleString()} cells)`,
    run() {
      useHighValue = !useHighValue;
      const row = Math.floor(rows / 2);
      const col = Math.floor(cols / 2);
      const nextValue = mapLeftValue(row, col) + (useHighValue ? 1 : -1);
      scenario.engine.setCellInput(scenario.sheetId, row, leftStartCol + col, String(nextValue));
      sink += readNumericCell(
        scenario.engine,
        scenario.sheetId,
        rows - 1,
        outputStartCol + cols - 1,
      );
    },
  };
}

function createScanSweepScenario(rows: number, cols: number): BenchScenario {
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

  const scenario = createBenchmarkEngine(sheet, rows + 2, outputStartCol + cols + 2);
  let useHighValue = false;

  return {
    label: `SCAN over ${rows}x${cols} spill (${(rows * cols).toLocaleString()} cells)`,
    run() {
      useHighValue = !useHighValue;
      const row = Math.floor(rows / 2);
      const col = Math.floor(cols / 2);
      const nextValue = scanValue(row, col) + (useHighValue ? 1 : -1);
      scenario.engine.setCellInput(scenario.sheetId, row, sourceStartCol + col, String(nextValue));
      sink += readNumericCell(
        scenario.engine,
        scenario.sheetId,
        rows - 1,
        outputStartCol + cols - 1,
      );
    },
  };
}

function createSortBySweepScenario(rowCount: number): BenchScenario {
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

  const scenario = createBenchmarkEngine(sheet, rowCount + 2, outputStartCol + 4);
  let useHighValue = false;

  return {
    label: `SORTBY over ${rowCount.toLocaleString()} rows with two sort keys`,
    run() {
      useHighValue = !useHighValue;
      const row = Math.floor(rowCount / 2);
      const nextKey = sortKey(row, rowCount) + (useHighValue ? rowCount : -rowCount);
      scenario.engine.setCellInput(scenario.sheetId, row, 1, String(nextKey));
      sink += readNumericCell(
        scenario.engine,
        scenario.sheetId,
        rowCount - 1,
        outputStartCol + 1,
      );
    },
  };
}

function createUniqueSweepScenario(rowCount: number): BenchScenario {
  const cardinality = Math.max(1, Math.floor(rowCount / UNIQUE_DUPLICATE_FACTOR));
  const sheet = createSheet(`sheet_unique_${rowCount}`, `UNIQUE_${rowCount}`);
  const outputStartCol = 2;

  for (let row = 0; row < rowCount; row++) {
    setNumberCell(sheet, row, 0, row % cardinality);
  }

  setFormulaCell(sheet, 0, outputStartCol, `=UNIQUE(${rangeRef(0, 0, rowCount, 1)})`);

  const scenario = createBenchmarkEngine(sheet, rowCount + 2, outputStartCol + 3);
  let useSecondValue = false;

  return {
    label: `UNIQUE over ${rowCount.toLocaleString()} rows with ${cardinality.toLocaleString()} distinct values`,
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
        cardinality - 1,
        outputStartCol,
      );
    },
  };
}

const mapSweepScenarios = MAP_SWEEP_SIZES.map(({ rows, cols }) =>
  createMapSweepScenario(rows, cols));
const scanSweepScenarios = SCAN_SWEEP_SIZES.map(({ rows, cols }) =>
  createScanSweepScenario(rows, cols));
const sortBySweepScenarios = SORTBY_SWEEP_ROWS.map((rows) =>
  createSortBySweepScenario(rows));
const uniqueSweepScenarios = UNIQUE_SWEEP_ROWS.map((rows) =>
  createUniqueSweepScenario(rows));

describe("formula hotspot scale sweeps", () => {
  // These sweeps focus on the highest-cost end-to-end workloads from the
  // representative hotspot pass so we can observe growth curves directly.
  for (const scenario of mapSweepScenarios) {
    bench(scenario.label, () => {
      scenario.run();
    });
  }

  for (const scenario of scanSweepScenarios) {
    bench(scenario.label, () => {
      scenario.run();
    });
  }

  for (const scenario of sortBySweepScenarios) {
    bench(scenario.label, () => {
      scenario.run();
    });
  }

  for (const scenario of uniqueSweepScenarios) {
    bench(scenario.label, () => {
      scenario.run();
    });
  }
});
