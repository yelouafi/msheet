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
        ["returns array type for an array constant", { formula: "=TYPE({1,2;3,4})", expected: 64 }],
        ["returns array type for a function-produced dynamic array", { formula: "=TYPE(SEQUENCE(2,2))", expected: 64 }],
      ]);
    });
});
