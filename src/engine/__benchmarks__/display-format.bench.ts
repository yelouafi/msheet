import { bench, describe } from "vitest";
import type { CellData } from "../core/types";
import { compileDisplayFormat } from "../display-format-compiler";
import { numberBackend } from "../numeric";
import {
  formatCellDisplay,
  formatCellValue,
  getCellDisplayColor,
} from "../../ui/cell-display";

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
  bench("formatCellDisplay general numeric", () => {
    formatCell(generalNumericCell);
  });

  bench("formatCellDisplay cached custom currency", () => {
    formatCell(customCurrencyCell);
  });

  bench("formatCellDisplay cached custom fraction", () => {
    formatCell(customFractionCell);
  });

  bench("formatCellDisplay cached custom date-time", () => {
    formatCell(customDateTimeCell);
  });

  bench("formatCellDisplay combined text + color", () => {
    formatCell(multiSectionColorCell);
  });

  bench("formatCellValue + getCellDisplayColor via memoized wrappers", () => {
    formatCellSeparateCalls(multiSectionColorCell);
  });

  bench("viewport-sized mixed formatting pass", () => {
    for (const cell of mixedViewportCells) {
      formatCell(cell);
    }
  });

  let compileCounter = 0;
  bench("compileDisplayFormat unique patterns", () => {
    const nextPattern = `[$€-407]#,##0.${"0".repeat((compileCounter % 4) + 1)};[Blue]-0.${"0".repeat((compileCounter % 3) + 1)};[Green]0;[Red]@`;
    consume(compileDisplayFormat(nextPattern).sections[0]?.kind);
    compileCounter++;
  });
});
