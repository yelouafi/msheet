import { bench, describe } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import type { Worksheet } from "@msheet/core/types";
import { cellKey } from "@msheet/core/cell-address";
import { numberBackend } from "@msheet/core/numeric";
import { unwrapCellValue } from "../../test-utils/cell-values";

const LARGE_FANOUT_FORMULA_COUNT = 10_000;
const LARGE_CHAIN_FORMULA_COUNT = 10_000;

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
  formulaCount: number,
): { engine: SpreadsheetEngine; sheetId: string } {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows: formulaCount + 10,
    cols: 10,
  });

  engine.replaceDocument({
    sheets: { [sheet.id]: sheet },
    sheetOrder: [sheet.id],
    config: { rows: formulaCount + 10, cols: 10 },
    namedRanges: {},
    tables: {},
  });

  return { engine, sheetId: sheet.id };
}

function createLargeFanoutSheet(): Worksheet {
  const sheet = createSheet("sheet_1", "Sheet1");
  sheet.cells[cellKey(0, 0)] = {
    input: "1",
    value: numberBackend.fromNumber(1),
  };

  for (let row = 1; row <= LARGE_FANOUT_FORMULA_COUNT; row++) {
    sheet.cells[cellKey(row, 0)] = {
      input: `=A1+${row}`,
      value: null,
    };
  }

  return sheet;
}

function createLargeChainSheet(): Worksheet {
  const sheet = createSheet("sheet_1", "Sheet1");
  sheet.cells[cellKey(0, 0)] = {
    input: "1",
    value: numberBackend.fromNumber(1),
  };

  for (let row = 1; row <= LARGE_CHAIN_FORMULA_COUNT; row++) {
    sheet.cells[cellKey(row, 0)] = {
      input: `=A${row}+1`,
      value: null,
    };
  }

  return sheet;
}

const largeFanout = createBenchmarkEngine(
  createLargeFanoutSheet(),
  LARGE_FANOUT_FORMULA_COUNT,
);
const largeChain = createBenchmarkEngine(
  createLargeChainSheet(),
  LARGE_CHAIN_FORMULA_COUNT,
);
const largeChainEditRow = Math.floor(LARGE_CHAIN_FORMULA_COUNT / 2);
let nextFanoutValue = 2;
let useParenthesizedChainEdit = false;

describe("large-scale formula recalc benchmarks", () => {
  bench("source edit through 10k-formula fanout", () => {
    largeFanout.engine.setCellInput(
      largeFanout.sheetId,
      0,
      0,
      String(nextFanoutValue),
    );
    nextFanoutValue = nextFanoutValue === 997 ? 2 : nextFanoutValue + 1;
    sink += Number(
      unwrapCellValue(
        largeFanout.engine.getCellData(
          largeFanout.sheetId,
          LARGE_FANOUT_FORMULA_COUNT,
          0,
        )?.value ?? null,
      ) ?? 0,
    );
  });

  bench("mid-chain formula edit through 10k-formula dependency chain", () => {
    largeChain.engine.setCellInput(
      largeChain.sheetId,
      largeChainEditRow,
      0,
      useParenthesizedChainEdit
        ? `=(A${largeChainEditRow})+1`
        : `=A${largeChainEditRow}+1`,
    );
    useParenthesizedChainEdit = !useParenthesizedChainEdit;
    sink += Number(
      unwrapCellValue(
        largeChain.engine.getCellData(
          largeChain.sheetId,
          LARGE_CHAIN_FORMULA_COUNT,
          0,
        )?.value ?? null,
      ) ?? 0,
    );
  });
});
