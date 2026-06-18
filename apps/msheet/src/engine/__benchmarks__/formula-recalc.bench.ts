import { bench, describe } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import type { Worksheet } from "@msheet/core/types";
import { cellKey } from "@msheet/core/cell-address";
import { numberBackend } from "@msheet/core/numeric";
import { unwrapCellValue } from "../../test-utils/cell-values";

const FANOUT_FORMULA_COUNT = 512;
const CHAIN_FORMULA_COUNT = 512;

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

function createBenchmarkEngine(sheet: Worksheet): { engine: SpreadsheetEngine; sheetId: string } {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows: 20,
    cols: 10,
  });

  engine.replaceDocument({
    sheets: { [sheet.id]: sheet },
    sheetOrder: [sheet.id],
    config: { rows: 20, cols: 10 },
    namedRanges: {},
    tables: {},
  });

  return { engine, sheetId: sheet.id };
}

function createFanoutSheet(): Worksheet {
  const sheet = createSheet("sheet_1", "Sheet1");
  sheet.cells[cellKey(0, 0)] = {
    input: "1",
    value: numberBackend.fromNumber(1),
  };

  for (let row = 1; row <= FANOUT_FORMULA_COUNT; row++) {
    sheet.cells[cellKey(row, 0)] = {
      input: `=A1+${row}`,
      value: null,
    };
  }

  return sheet;
}

function createChainSheet(): Worksheet {
  const sheet = createSheet("sheet_1", "Sheet1");
  sheet.cells[cellKey(0, 0)] = {
    input: "1",
    value: numberBackend.fromNumber(1),
  };

  for (let row = 1; row <= CHAIN_FORMULA_COUNT; row++) {
    sheet.cells[cellKey(row, 0)] = {
      input: `=A${row}+1`,
      value: null,
    };
  }

  return sheet;
}

const fanout = createBenchmarkEngine(createFanoutSheet());
const chain = createBenchmarkEngine(createChainSheet());
const chainEditRow = Math.floor(CHAIN_FORMULA_COUNT / 2);
let nextFanoutValue = 2;
let useParenthesizedChainEdit = false;

describe("formula recalc benchmarks", () => {
  bench("source edit through 512-formula fanout", () => {
    fanout.engine.setCellInput(fanout.sheetId, 0, 0, String(nextFanoutValue));
    nextFanoutValue = nextFanoutValue === 97 ? 2 : nextFanoutValue + 1;
    sink += Number(
      unwrapCellValue(
        fanout.engine.getCellData(fanout.sheetId, FANOUT_FORMULA_COUNT, 0)?.value ?? null,
      ) ?? 0,
    );
  });

  bench("mid-chain formula edit through 512-formula dependency chain", () => {
    chain.engine.setCellInput(
      chain.sheetId,
      chainEditRow,
      0,
      useParenthesizedChainEdit
        ? `=(A${chainEditRow})+1`
        : `=A${chainEditRow}+1`,
    );
    useParenthesizedChainEdit = !useParenthesizedChainEdit;
    sink += Number(
      unwrapCellValue(
        chain.engine.getCellData(chain.sheetId, CHAIN_FORMULA_COUNT, 0)?.value ?? null,
      ) ?? 0,
    );
  });
});
