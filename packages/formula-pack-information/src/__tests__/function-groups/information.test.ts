import { describe, it } from "vitest";
import { SpreadsheetError } from "@msheet/core/errors";
import {
  ErrorType,
  dateSerial,
  err,
  matrix,
  runAuditCase,
  type AuditFormulaCase,
} from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

const nGrid = [["Data"], [7], ["Even"], [true], [dateSerial(2011, 4, 17)]];

const isFunctionsGrid = [
  ["Data"],
  ["Gold"],
  ["Region1"],
  [new SpreadsheetError(ErrorType.REF)],
  [330.92],
  [new SpreadsheetError(ErrorType.NA)],
];

const typeGrid = [["Data"], ["Smith"]];

const ifErrorGrid = [
  [null, null],
  [210, 35],
  [55, 0],
  [null, 23],
];

const rangeCheckCells = {
  "1,0": 50,
  "2,0": 100,
};

const weekdayNameCells = {
  "1,3": "Sunday",
  "2,3": "Monday",
  "3,3": "Tuesday",
  "4,3": "Wednesday",
  "5,3": "Thursday",
  "6,3": "Friday",
  "7,3": "Saturday",
  "1,5": 3,
};

const switchCells = {
  "1,0": dateSerial(2018, 1, 1),
  "2,0": 99,
  "3,0": 99,
  "4,0": 2,
  "5,0": 3,
};

const andRangeCells = {
  "1,0": true,
  "2,0": true,
};

const orXorRangeCells = {
  "1,0": false,
  "2,0": true,
};

const noLogicalRangeCells = {
  "1,0": "north",
};

describe("conformity audit: batch 3 information (information)", () => {
  describe("N - Microsoft Support", () => {
      runCases([
        ["returns a numeric argument unchanged", { formula: "=N(A2)", grid: nGrid, expected: 7 }],
        ["returns zero for text", { formula: "=N(A3)", grid: nGrid, expected: 0 }],
        ["returns one for TRUE", { formula: "=N(A4)", grid: nGrid, expected: 1 }],
        ["returns the date serial for a date cell", { formula: "=N(A5)", grid: nGrid, expected: dateSerial(2011, 4, 17) }],
        ["returns zero for quoted numeric text", { formula: '=N("7")', expected: 0 }],
      ]);
    });

  describe("IS functions - Microsoft Support", () => {
      runCases([
        ["recognizes TRUE as a logical value", { formula: "=ISLOGICAL(TRUE)", expected: true }],
        ["does not treat quoted TRUE as logical", { formula: '=ISLOGICAL("TRUE")', expected: false }],
        ["recognizes a direct number", { formula: "=ISNUMBER(4)", expected: true }],
        ["treats G8 as a valid reference", { formula: "=ISREF(G8)", expected: true }],
        ["treats XYZ1 as an invalid reference", { formula: "=ISREF(XYZ1)", expected: false }],
        ["returns false when the referenced cell is not blank", { formula: "=ISBLANK(A2)", grid: isFunctionsGrid, expected: false }],
        ["recognizes a reference error cell", { formula: "=ISERROR(A4)", grid: isFunctionsGrid, expected: true }],
        ["does not treat #REF! as #N/A", { formula: "=ISNA(A4)", grid: isFunctionsGrid, expected: false }],
        ["recognizes a #N/A cell", { formula: "=ISNA(A6)", grid: isFunctionsGrid, expected: true }],
        ["does not count #N/A as ISERR", { formula: "=ISERR(A6)", grid: isFunctionsGrid, expected: false }],
        ["recognizes a numeric cell", { formula: "=ISNUMBER(A5)", grid: isFunctionsGrid, expected: true }],
        ["recognizes a text cell", { formula: "=ISTEXT(A3)", grid: isFunctionsGrid, expected: true }],
        ["returns TRUE for a cell that contains a formula", { formula: "=ISFORMULA(A1)", cells: { "0,0": "=1+1" }, expected: true }],
        ["returns FALSE for a cell that does not contain a formula", { formula: "=ISFORMULA(A1)", cells: { "0,0": 5 }, expected: false }],
        ["returns TRUE when every cell in the range is a boolean", { formula: "=ISLOGICAL(A1:A3)", cells: { "0,0": true, "1,0": false, "2,0": true }, expected: matrix([[true], [true], [true]]) }],
        ["returns FALSE when every cell in the range is text", { formula: "=ISNONTEXT(A1:A3)", cells: { "0,0": "alpha", "1,0": "beta", "2,0": "gamma" }, expected: matrix([[false], [false], [false]]) }],
      ]);
    });

  describe("ERROR.TYPE - Microsoft Support", () => {
      runCases([
        ["maps #DIV/0! to code 2", { formula: "=ERROR.TYPE(1/0)", expected: 2 }],
        ["maps #N/A to code 7", { formula: "=ERROR.TYPE(NA())", expected: 7 }],
        ["maps #NAME? to code 5", { formula: "=ERROR.TYPE(_missing_name)", expected: 5 }],
        ["returns #N/A for a non-error argument", { formula: "=ERROR.TYPE(1)", expected: err(ErrorType.NA) }],
      ]);
    });

  describe("ISEVEN - Microsoft Support", () => {
      runCases([
        ["returns false for negative odd one", { formula: "=ISEVEN(-1)", expected: false }],
        ["truncates decimals before testing parity", { formula: "=ISEVEN(2.5)", expected: true }],
        ["returns false for five", { formula: "=ISEVEN(5)", expected: false }],
        ["treats zero as even", { formula: "=ISEVEN(0)", expected: true }],
        ["rejects numeric text as nonnumeric input", { formula: '=ISEVEN("2")', expected: err(ErrorType.VALUE) }],
        ["rejects booleans as nonnumeric input", { formula: "=ISEVEN(TRUE)", expected: err(ErrorType.VALUE) }],
      ]);
    });

  describe("ISODD - Microsoft Support", () => {
      runCases([
        ["returns true for negative odd one", { formula: "=ISODD(-1)", expected: true }],
        ["truncates decimals before testing odd parity", { formula: "=ISODD(2.5)", expected: false }],
        ["returns true for five", { formula: "=ISODD(5)", expected: true }],
        ["rejects numeric text as nonnumeric input", { formula: '=ISODD("3")', expected: err(ErrorType.VALUE) }],
      ]);
    });

  describe("TYPE - Microsoft Support", () => {
      runCases([
        ["returns text type for a text cell", { formula: "=TYPE(A2)", grid: typeGrid, expected: 2 }],
        ["returns text type for concatenated text", { formula: '="Mr. "&A2', grid: typeGrid, expected: "Mr. Smith" }],
        ["returns text type for the concatenated expression result", { formula: '=TYPE("Mr. "&A2)', grid: typeGrid, expected: 2 }],
        ["returns error type when numeric addition hits text", { formula: "=TYPE(2+A2)", grid: typeGrid, expected: 16 }],
        ["classifies an invalid row endpoint as an error", { formula: "=TYPE(A1048576:A1048577)", expected: 16 }],
        ["classifies an invalid column endpoint as an error", { formula: "=TYPE(XFD1:XFE1)", expected: 16 }],
        ["classifies an invalid point as an error", { formula: "=TYPE(A1048577)", expected: 16 }],
        ["classifies a valid whole column without materializing it", { formula: "=TYPE(A1:A1048576)", expected: 64 }],
        ["classifies a valid last row without materializing it", { formula: "=TYPE(A1048576:XFD1048576)", expected: 64 }],
        ["returns array type for an array constant", { formula: "=TYPE({1,2;3,4})", expected: 64 }],
        ["returns array type for a function-produced dynamic array", { formula: "=TYPE(SEQUENCE(2,2))", expected: 64 }],
      ]);
    });

  describe("runtime regression coverage", () => {
    runCases([
      ["N converts TRUE to one", { formula: "=N(TRUE)", expected: 1 }],
      ["N converts FALSE to zero", { formula: "=N(FALSE)", expected: 0 }],
      ["N converts quoted numeric text to zero", { formula: '=N("42")', expected: 0 }],
      ["N converts blank cells to zero", { formula: "=N(A1)", expected: 0 }],
      ["ISNUMBER recognizes numeric expressions", { formula: "=ISNUMBER(1+2)", expected: true }],
      ["ISTEXT recognizes text literals", { formula: '=ISTEXT("hello")', expected: true }],
      ["ISBLANK recognizes blank cells", { formula: "=ISBLANK(A1)", expected: true }],
      ["ISNUMBER rejects text literals", { formula: '=ISNUMBER("hello")', expected: false }],
      ["ISERROR recognizes calculation errors", { formula: "=ISERROR(1/0)", expected: true }],
      ["ISERR recognizes non-#N/A errors", { formula: "=ISERR(1/0)", expected: true }],
      ["ISNA recognizes #N/A", { formula: "=ISNA(NA())", expected: true }],
      ["ISERR does not recognize #N/A", { formula: "=ISERR(NA())", expected: false }],
      ["ISLOGICAL recognizes booleans", { formula: "=ISLOGICAL(TRUE)", expected: true }],
      ["ISNONTEXT recognizes blank cells", { formula: "=ISNONTEXT(A1)", expected: true }],
      ["TYPE returns text code", { formula: '=TYPE("hello")', expected: 2 }],
      ["TYPE returns logical code", { formula: "=TYPE(TRUE)", expected: 4 }],
      ["TYPE returns error code for calculation errors", { formula: "=TYPE(1/0)", expected: 16 }],
      ["TYPE returns error code for #N/A", { formula: "=TYPE(NA())", expected: 16 }],
      ["TYPE returns array code for ranges", {
        formula: "=TYPE(A1:B2)",
        cells: { "0,0": 1, "0,1": 2, "1,0": 3, "1,1": 4 },
        expected: 64,
      }],
      ["ISEVEN truncates decimals before checking parity", { formula: "=ISEVEN(2.5)", expected: true }],
      ["ISODD truncates decimals before checking parity", { formula: "=ISODD(2.5)", expected: false }],
      ["ISODD recognizes negative odd numbers", { formula: "=ISODD(-1)", expected: true }],
      ["ISEVEN recognizes zero", { formula: "=ISEVEN(0)", expected: true }],
      ["resolves localized French parity predicates", {
        formula: "=EST.PAIR(2,5)",
        dialect: { decimalSeparator: "," },
        context: { decimalSeparator: "," },
        expected: true,
      }],
      ["resolves localized French odd predicates", {
        formula: "=EST.IMPAIR(-1)",
        dialect: { decimalSeparator: "," },
        context: { decimalSeparator: "," },
        expected: true,
      }],
    ]);

    runCases([
      ["lifts ISNUMBER over arrays without propagating cell errors", {
        formula: "=ISNUMBER(A1:A5)",
        cells: { "0,0": 7, "1,0": "hello", "2,0": null, "3,0": new SpreadsheetError(ErrorType.NA), "4,0": new SpreadsheetError(ErrorType.VALUE) },
        expected: matrix([[true], [false], [false], [false], [false]]),
      }],
      ["lifts ISTEXT over arrays without propagating cell errors", {
        formula: "=ISTEXT(A1:A5)",
        cells: { "0,0": 7, "1,0": "hello", "2,0": null, "3,0": new SpreadsheetError(ErrorType.NA), "4,0": new SpreadsheetError(ErrorType.VALUE) },
        expected: matrix([[false], [true], [false], [false], [false]]),
      }],
      ["lifts ISBLANK over arrays without propagating cell errors", {
        formula: "=ISBLANK(A1:A5)",
        cells: { "0,0": 7, "1,0": "hello", "2,0": null, "3,0": new SpreadsheetError(ErrorType.NA), "4,0": new SpreadsheetError(ErrorType.VALUE) },
        expected: matrix([[false], [false], [true], [false], [false]]),
      }],
      ["lifts ISERROR over arrays without propagating cell errors", {
        formula: "=ISERROR(A1:A5)",
        cells: { "0,0": 7, "1,0": "hello", "2,0": null, "3,0": new SpreadsheetError(ErrorType.NA), "4,0": new SpreadsheetError(ErrorType.VALUE) },
        expected: matrix([[false], [false], [false], [true], [true]]),
      }],
      ["lifts ISERR over arrays without propagating cell errors", {
        formula: "=ISERR(A1:A5)",
        cells: { "0,0": 7, "1,0": "hello", "2,0": null, "3,0": new SpreadsheetError(ErrorType.NA), "4,0": new SpreadsheetError(ErrorType.VALUE) },
        expected: matrix([[false], [false], [false], [false], [true]]),
      }],
      ["lifts ISNA over arrays without propagating cell errors", {
        formula: "=ISNA(A1:A5)",
        cells: { "0,0": 7, "1,0": "hello", "2,0": null, "3,0": new SpreadsheetError(ErrorType.NA), "4,0": new SpreadsheetError(ErrorType.VALUE) },
        expected: matrix([[false], [false], [false], [true], [false]]),
      }],
      ["lifts ISLOGICAL over arrays", {
        formula: "=ISLOGICAL(A1:A4)",
        cells: { "0,0": true, "1,0": "hello", "2,0": new SpreadsheetError(ErrorType.DIV0), "3,0": new SpreadsheetError(ErrorType.NA) },
        expected: matrix([[true], [false], [false], [false]]),
      }],
      ["lifts ISNONTEXT over arrays", {
        formula: "=ISNONTEXT(A1:A4)",
        cells: { "0,0": true, "1,0": "hello", "2,0": new SpreadsheetError(ErrorType.DIV0), "3,0": new SpreadsheetError(ErrorType.NA) },
        expected: matrix([[true], [false], [true], [true]]),
      }],
      ["lifts ERROR.TYPE over arrays with per-cell error handling", {
        formula: "=ERROR.TYPE(A1:A4)",
        cells: { "0,0": true, "1,0": "hello", "2,0": new SpreadsheetError(ErrorType.DIV0), "3,0": new SpreadsheetError(ErrorType.NA) },
        expected: matrix([[err(ErrorType.NA)], [err(ErrorType.NA)], [2], [7]]),
      }],
      ["lifts ISEVEN over arrays with per-cell coercion", {
        formula: "=ISEVEN(A1:A5)",
        cells: { "0,0": 2.5, "1,0": -1, "2,0": 0, "3,0": "hello", "4,0": new SpreadsheetError(ErrorType.NA) },
        expected: matrix([[true], [false], [true], [err(ErrorType.VALUE)], [err(ErrorType.NA)]]),
      }],
      ["lifts ISODD over arrays with per-cell coercion", {
        formula: "=ISODD(A1:A5)",
        cells: { "0,0": 2.5, "1,0": -1, "2,0": 0, "3,0": "hello", "4,0": new SpreadsheetError(ErrorType.NA) },
        expected: matrix([[false], [true], [false], [err(ErrorType.VALUE)], [err(ErrorType.NA)]]),
      }],
    ]);
  });
});
