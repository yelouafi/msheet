import {afterAll, bench, describe, expect} from "vitest";
import type {CellData} from "@msheet/core/types";
import {numberBackend} from "@msheet/core/numeric";
import {formatCellDisplay, formatCellValue, getCellDisplayColor} from "../src/index";

const failures: unknown[] = [];
function checkedBench(name: string, run: () => void) {
  bench(name, () => {try {run();} catch (error) {failures.push(error); throw error;}});
}
const BENCH_LOCALE = "en-US";
const BENCH_DATE_ORDER = "browser" as const;
const BENCH_DECIMAL_SEPARATOR = ".";
const BENCH_THOUSANDS_SEPARATOR = ",";

let sink = 0;

function consume(value: string | undefined): void {
  sink += value?.length ?? 0;
}

function formatCell(cell: CellData): void {
  const display = formatCellDisplay(
    cell,
    BENCH_LOCALE,
    BENCH_DATE_ORDER,
    BENCH_DECIMAL_SEPARATOR,
    BENCH_THOUSANDS_SEPARATOR,
  );
  consume(display.text);
  consume(display.color);
}

function formatCellSeparateCalls(cell: CellData): void {
  consume(
    formatCellValue(
      cell,
      BENCH_LOCALE,
      BENCH_DATE_ORDER,
      BENCH_DECIMAL_SEPARATOR,
      BENCH_THOUSANDS_SEPARATOR,
    ),
  );
  consume(
    getCellDisplayColor(
      cell,
      BENCH_LOCALE,
      BENCH_DATE_ORDER,
      BENCH_DECIMAL_SEPARATOR,
      BENCH_THOUSANDS_SEPARATOR,
    ),
  );
}

const generalNumericCell: CellData = {
  input: "=0.1+0.2",
  value: numberBackend.fromNumber(0.1 + 0.2),
};

const customCurrencyCell: CellData = {
  input: "1000.12",
  value: numberBackend.fromNumber(1000.12),
  format: { displayFormat: "[$€-407]#,##0.00" },
};

const customFractionCell: CellData = {
  input: "1.2",
  value: numberBackend.fromNumber(1.2),
  format: { displayFormat: "# ??/??" },
};

const customDateTimeCell: CellData = {
  input: "2024-01-02 15:59:00",
  value: numberBackend.fromNumber(45293.665972222225),
  format: { displayFormat: "dddd, mmmm d, yyyy h:mm:ss A/P" },
};

const multiSectionColorCell: CellData = {
  input: "-12.5",
  value: numberBackend.fromNumber(-12.5),
  format: { displayFormat: "0.00;[Blue]-0.00;[Green]0.00;[Red]@" },
};

const mixedViewportCells: CellData[] = Array.from({ length: 512 }, (_, index) => {
  switch (index % 5) {
    case 0:
      return {
        input: String(index + 0.125),
        value: numberBackend.fromNumber(index + 0.125),
      };
    case 1:
      return {
        input: String(index * 101.01),
        value: numberBackend.fromNumber(index * 101.01),
        format: { displayFormat: "#,##0.00" },
      };
    case 2:
      return {
        input: String((index % 7) + 0.2),
        value: numberBackend.fromNumber((index % 7) + 0.2),
        format: { displayFormat: "# ?/?" },
      };
    case 3:
      return {
        input: "2024-01-02 15:59:00",
        value: numberBackend.fromNumber(45293.665972222225 + (index % 24) / 24),
        format: { displayFormat: "yyyy-mm-dd h:mm:ss A/P" },
      };
    default:
      return {
        input: index % 2 === 0 ? String(index - 200) : `label-${index}`,
        value: index % 2 === 0 ? numberBackend.fromNumber(index - 200) : `label-${index}`,
        format: { displayFormat: "0.00;[Blue]-0.00;[Green]0.00;[Red]@" },
      };
  }
});

describe("display format benchmarks", () => {
  checkedBench("formatCellDisplay general numeric", () => {
    formatCell(generalNumericCell);
  });

  checkedBench("formatCellDisplay cached custom currency", () => {
    formatCell(customCurrencyCell);
  });

  checkedBench("formatCellDisplay cached custom fraction", () => {
    formatCell(customFractionCell);
  });

  checkedBench("formatCellDisplay cached custom date-time", () => {
    formatCell(customDateTimeCell);
  });

  checkedBench("formatCellDisplay combined text + color", () => {
    formatCell(multiSectionColorCell);
  });

  checkedBench("formatCellValue + getCellDisplayColor via memoized wrappers", () => {
    formatCellSeparateCalls(multiSectionColorCell);
  });

  checkedBench("viewport-sized mixed formatting pass", () => {
    for (const cell of mixedViewportCells) {
      formatCell(cell);
    }
  });

});

function verifyDisplays() {
  const display = (cell: CellData) => formatCellDisplay(cell, BENCH_LOCALE, BENCH_DATE_ORDER, BENCH_DECIMAL_SEPARATOR, BENCH_THOUSANDS_SEPARATOR);
  const fixed = [generalNumericCell, customCurrencyCell, customFractionCell, customDateTimeCell, multiSectionColorCell];
  const expected = [{text: "0.3"}, {text: "€1,000.12"}, {text: "1 1/5"},
    {text: "Tuesday, January 2, 2024 3:59:00 P"}, {text: "-12.50", color: "#0000ff"}];
  fixed.forEach((cell, index) => expect(display(cell)).toEqual(expected[index]));
  mixedViewportCells.forEach((cell, index) => {
    let result: {text: string; color?: string};
    switch (index % 5) {
      case 0: result = {text: String(index + 0.125)}; break;
      case 1: result = {text: (index * 101.01).toLocaleString("en-US", {minimumFractionDigits: 2, maximumFractionDigits: 2})}; break;
      case 2: result = {text: index % 7 ? `${index % 7} 1/5` : "1/5"}; break;
      case 3: {
        const hours = 15 + index % 24, hour = hours % 24;
        result = {text: `2024-01-0${2 + Math.floor(hours / 24)} ${hour % 12 || 12}:59:00 ${hour < 12 ? "A" : "P"}`};
        break;
      }
      default: result = index % 2 ? {text: `label-${index}`, color: "#ff0000"}
        : index < 200 ? {text: (index - 200).toFixed(2), color: "#0000ff"}
        : {text: (index - 200).toFixed(2)};
    }
    expect(display(cell)).toEqual(result);
    expect(formatCellValue(cell, BENCH_LOCALE, BENCH_DATE_ORDER, BENCH_DECIMAL_SEPARATOR, BENCH_THOUSANDS_SEPARATOR)).toBe(result.text);
    expect(getCellDisplayColor(cell, BENCH_LOCALE, BENCH_DATE_ORDER, BENCH_DECIMAL_SEPARATOR, BENCH_THOUSANDS_SEPARATOR)).toBe(result.color);
  });
}
verifyDisplays();
afterAll(() => {
  if (failures.length) throw failures[0];
  verifyDisplays();
  expect(sink).toBeGreaterThan(0);
});
