import { describe, it } from "vitest";
import {
  ErrorType,
  approx,
  dateSerial,
  err,
  matrix,
  runAuditCase,
  timeSerial,
  type AuditFormulaCase,
} from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conversion runtime regression coverage", () => {
  describe("scalar helpers", () => {
    runCases([
      ["converts values across radices", {
        formula: '=BASE(255,16)&":"&BASE(15,2,10)&":"&BASE(16.9,2)&":"&DECIMAL("ff",16)&":"&DECIMAL(111,2)&":"&DECIMAL("zap",36)',
        expected: "FF:0000001111:10000:255:7:45745",
      }],
      ["supports localized French BASE and DECIMAL", {
        formula: '=BASE(31;16)&":"&DECIMAL("1F";16)',
        dialect: { decimalSeparator: "," },
        context: { decimalSeparator: "," },
        expected: "1F:31",
      }],
      ["returns #NUM! for negative BASE input", {
        formula: "=BASE(-1,2)",
        expected: err(ErrorType.NUM),
      }],
      ["returns #NUM! for invalid DECIMAL digits", {
        formula: '=DECIMAL("2",2)',
        expected: err(ErrorType.NUM),
      }],
      ["parses localized numeric text with VALUE", {
        formula: '=VALUE("1.234,5")',
        context: {
          locale: "fr-FR",
          decimalSeparator: ",",
          thousandsSeparator: ".",
        },
        expected: 1234.5,
      }],
      ["parses temporal text with VALUE", {
        formula: '=VALUE("02/01/2024 15:04:05")',
        context: { locale: "en-GB", dateOrderPreference: "browser" },
        expected: approx(dateSerial(2024, 1, 2, 15, 4, 5)),
      }],
      ["splits localized date-time text with DATEVALUE", {
        formula: '=DATEVALUE("02/01/2024 15:04:05")',
        context: { locale: "en-GB", dateOrderPreference: "browser" },
        expected: dateSerial(2024, 1, 2),
      }],
      ["splits localized date-time text with TIMEVALUE", {
        formula: '=TIMEVALUE("02/01/2024 15:04:05")',
        context: { locale: "en-GB", dateOrderPreference: "browser" },
        expected: approx(timeSerial(15, 4, 5)),
      }],
      ["returns zero for TIMEVALUE date-only text", {
        formula: '=TIMEVALUE("02/01/2024")',
        context: { locale: "en-GB", dateOrderPreference: "browser" },
        expected: 0,
      }],
      ["returns #VALUE! for DATEVALUE time-only text", {
        formula: '=DATEVALUE("15:04:05")',
        expected: err(ErrorType.VALUE),
      }],
    ]);
  });

  describe("array lifting", () => {
    runCases([
      ["lifts VALUE over arrays and preserves per-cell parse errors", {
        formula: "=VALUE(A1:A3)",
        cells: {
          "0,0": "1.5",
          "1,0": "2024-01-02 15:04:05",
          "2,0": "bad",
        },
        expected: matrix([
          [1.5],
          [approx(dateSerial(2024, 1, 2, 15, 4, 5))],
          [err(ErrorType.VALUE)],
        ]),
      }],
      ["lifts DATEVALUE over arrays and preserves per-cell parse errors", {
        formula: "=DATEVALUE(A1:A3)",
        cells: {
          "0,0": "2024-01-02 15:04:05",
          "1,0": "2024-02-29",
          "2,0": "15:04:05",
        },
        expected: matrix([
          [dateSerial(2024, 1, 2)],
          [dateSerial(2024, 2, 29)],
          [err(ErrorType.VALUE)],
        ]),
      }],
      ["lifts TIMEVALUE over arrays", {
        formula: "=TIMEVALUE(A1:A3)",
        cells: {
          "0,0": "2024-01-02 15:04:05",
          "1,0": "2024-02-29",
          "2,0": "15:04:05",
        },
        expected: matrix([
          [approx(timeSerial(15, 4, 5))],
          [0],
          [approx(timeSerial(15, 4, 5))],
        ]),
      }],
      ["lifts NUMBERVALUE separators over arrays and preserves per-cell validation", {
        formula: "=NUMBERVALUE(A1:A3,B1:B3,C1:C3)",
        cells: {
          "0,0": "1,5",
          "1,0": "2.500,25",
          "2,0": "3|250~5",
          "0,1": ",",
          "1,1": ",",
          "2,1": "~",
          "0,2": ".",
          "1,2": ".",
          "2,2": "~",
        },
        expected: matrix([[1.5], [2500.25], [err(ErrorType.VALUE)]]),
      }],
      ["lifts NUMBERVALUE defaults over arrays", {
        formula: "=NUMBERVALUE(A1:A3)",
        cells: {
          "0,0": "1.5",
          "1,0": "2,500.25",
          "2,0": "bad",
        },
        expected: matrix([[1.5], [2500.25], [err(ErrorType.VALUE)]]),
      }],
      ["lifts base conversion helpers over arrays and preserves per-cell conversion errors", {
        formula: '=DEC2BIN(A1:A3,B1:B3)&":"&BASE(C1:C3,D1:D3,E1:E3)&":"&DECIMAL(F1:F3,G1:G3)',
        cells: {
          "0,0": 15,
          "1,0": 255,
          "2,0": 512,
          "0,1": 8,
          "1,1": 8,
          "2,1": 2,
          "0,2": 255,
          "1,2": 15,
          "2,2": 16.9,
          "0,3": 16,
          "1,3": 2,
          "2,3": 2,
          "0,4": 0,
          "1,4": 10,
          "2,4": 0,
          "0,5": "ff",
          "1,5": "111",
          "2,5": "2",
          "0,6": 16,
          "1,6": 2,
          "2,6": 2,
        },
        expected: matrix([
          ["00001111:FF:255"],
          ["11111111:0000001111:7"],
          [err(ErrorType.NUM)],
        ]),
      }],
      ["returns #VALUE! for mismatched lifted BASE shapes", {
        formula: "=BASE(A1:A3,B1:B2)",
        cells: { "0,0": 1, "1,0": 2, "2,0": 3, "0,1": 1, "1,1": 2 },
        expected: err(ErrorType.VALUE),
      }],
    ]);
  });
});
