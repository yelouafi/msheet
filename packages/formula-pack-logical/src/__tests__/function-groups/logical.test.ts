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
const frenchDialect = { decimalSeparator: "," };
const frenchContext = { decimalSeparator: "," };

describe("conformity audit: batch 3 information (logical)", () => {
  describe("TRUE - Microsoft Support", () => {
      runCases([
        ["returns TRUE() from the IF example", { formula: "=IF(A1=1,TRUE())", cells: { "0,0": 1 }, expected: true }],
        ["returns TRUE without parentheses from the IF example", { formula: "=IF(A1=1,TRUE)", cells: { "0,0": 1 }, expected: true }],
      ]);
    });

  describe("LAMBDA - Microsoft Support", () => {
      runCases([
        ["returns calc error when a lambda is defined but not called", { formula: "=LAMBDA(number,number+1)", expected: err(ErrorType.CALC) }],
        ["evaluates the direct-call example from step 2", { formula: "=LAMBDA(number,number+1)(1)", expected: 2 }],
      ]);
    });

  describe("IF - Microsoft Support", () => {
      runCases([
        ["returns the over-budget branch from the syntax example", { formula: '=IF(A2>B2,"Over Budget","OK")', cells: { "1,0": 120, "1,1": 100 }, expected: "Over Budget" }],
        ["returns a subtraction result when the compared values are equal", { formula: '=IF(A2=B2,B4-A4,"")', cells: { "1,0": 100, "1,1": 100, "3,0": 40, "3,1": 70 }, expected: 30 }],
        ["returns 1 from the simple text-comparison example", { formula: '=IF(C2="Yes",1,2)', cells: { "1,2": "Yes" }, expected: 1 }],
        ["returns Yes from the simple numeric-comparison example", { formula: '=IF(C2=1,"Yes","No")', cells: { "1,2": 1 }, expected: "Yes" }],
        ["returns the within-budget text example branch", { formula: '=IF(C2>B2,"Over Budget","Within Budget")', cells: { "1,1": 100, "1,2": 120 }, expected: "Over Budget" }],
        ["returns the numeric difference branch", { formula: '=IF(C2>B2,C2-B2,0)', cells: { "1,1": 100, "1,2": 120 }, expected: 20 }],
        ["calculates sales tax from the final example", { formula: '=IF(E7="Yes",F5*0.0825,0)', cells: { "6,4": "Yes", "4,5": 100 }, expected: 8.25 }],
        ["evaluates array branches lazily per cell", {
          formula: "=IF(A1:A3>0, 1/A1:A3, 0)",
          cells: { "0,0": 2, "1,0": 0, "2,0": 4 },
          expected: matrix([[0.5], [0], [0.25]]),
        }],
      ]);
    });

  describe("IFERROR - Microsoft Support", () => {
      runCases([
        ["returns the quotient when no error occurs", { formula: '=IFERROR(A2/B2,"Error in calculation")', grid: ifErrorGrid, expected: 6 }],
        ["returns the fallback text on divide-by-zero", { formula: '=IFERROR(A3/B3,"Error in calculation")', grid: ifErrorGrid, expected: "Error in calculation" }],
        ["returns zero when blank divided by 23 does not error", { formula: '=IFERROR(A4/B4,"Error in calculation")', grid: ifErrorGrid, expected: 0 }],
        // Excel 16.114.1 loc20: blank in formulas; the runtime projects it as cell zero.
        ["preserves a blank fallback cell (loc20)", { formula: "=IFERROR(1/0,A1)", cells: {}, expected: null }],
      ]);
    });

  describe("IFNA - Microsoft Support", () => {
      runCases([
        ["returns the value when no #N/A occurs", { formula: '=IFNA(1+1,"missing")', expected: 2 }],
        ["returns the fallback when value is #N/A", { formula: '=IFNA(NA(),"missing")', expected: "missing" }],
        ["propagates non-#N/A errors instead of replacing them", { formula: '=IFNA(1/0,"missing")', expected: err(ErrorType.DIV0) }],
        // IFNA follows the loc20 IFERROR ruling; it was not probed separately.
        ["preserves a blank fallback cell (loc20 IFERROR ruling)", { formula: "=IFNA(NA(),A1)", cells: {}, expected: null }],
      ]);
    });

  describe("AND - Microsoft Support", () => {
      runCases([
        ["returns true when A2 is within the range", { formula: "=AND(A2>1,A2<100)", cells: rangeCheckCells, expected: true }],
        ["returns A2 when both conditions are true", { formula: '=IF(AND(A2<A3,A2<100),A2,"The value is out of range")', cells: rangeCheckCells, expected: 50 }],
        ["returns the message when A3 fails the upper bound", { formula: '=IF(AND(A3>1,A3<100),A3,"The value is out of range")', cells: rangeCheckCells, expected: "The value is out of range" }],
        ["ignores blank cells in a referenced range", { formula: "=AND(A1:A3)", cells: andRangeCells, expected: true }],
        ["returns #VALUE! when a referenced range contains no logical values", { formula: "=AND(A1:A2)", cells: noLogicalRangeCells, expected: err(ErrorType.VALUE) }],
        ["returns #VALUE! when called with zero arguments", { formula: "=AND()", expected: err(ErrorType.VALUE) }],
      ]);
    });

  describe("XOR - Microsoft Support", () => {
      runCases([
        ["returns false when both tests are true", { formula: "=XOR(3>0,2<9)", expected: false }],
        ["returns false when both tests are false", { formula: "=XOR(3>12,4>6)", expected: false }],
        ["ignores blanks while evaluating a referenced range", { formula: "=XOR(A1:A3)", cells: orXorRangeCells, expected: true }],
      ]);
    });

  describe("OR - Microsoft Support", () => {
      runCases([
        ["returns true when A2 satisfies the range check", { formula: "=OR(A2>1,A2<100)", cells: rangeCheckCells, expected: true }],
        ["returns A3 when either OR condition is true", { formula: '=IF(OR(A2>1,A2<100),A3,"The value is out of range")', cells: rangeCheckCells, expected: 100 }],
        ["returns the message when neither OR condition is true", { formula: '=IF(OR(A2<0,A2>50),A2,"The value is out of range")', cells: rangeCheckCells, expected: "The value is out of range" }],
        ["ignores blanks while scanning a referenced range", { formula: "=OR(A1:A3)", cells: orXorRangeCells, expected: true }],
        ["returns #VALUE! when a referenced range contains no logical values", { formula: "=OR(A1:A2)", cells: noLogicalRangeCells, expected: err(ErrorType.VALUE) }],
      ]);
    });

  describe("IFS - Microsoft Support", () => {
      runCases([
        ["returns the A grade from the first example", { formula: '=IFS(A2>89,"A",A2>79,"B",A2>69,"C",A2>59,"D",TRUE,"F")', cells: { "1,0": 95 }, expected: "A" }],
        ["falls back to the TRUE default in the grade example", { formula: '=IFS(A2>89,"A",A2>79,"B",A2>69,"C",A2>59,"D",TRUE,"F")', cells: { "1,0": 58 }, expected: "F" }],
        ["returns the weekday label from the multi-branch lookup example", { formula: '=IFS(F2=1,D2,F2=2,D3,F2=3,D4,F2=4,D5,F2=5,D6,F2=6,D7,F2=7,D8)', cells: weekdayNameCells, expected: "Tuesday" }],
        ["skips an omitted result for a false branch", { formula: '=IFS(FALSE,,TRUE,"ok")', expected: "ok" }],
        ["coerces a zero logical_test to FALSE", { formula: '=IFS(0,"zero",TRUE,"fallback")', expected: "fallback" }],
      ]);
    });

  describe("SWITCH - Microsoft Support", () => {
      runCases([
        ["maps a weekday number to Monday", { formula: '=SWITCH(WEEKDAY(A2),1,"Sunday",2,"Monday",3,"Tuesday","No match")', cells: switchCells, expected: "Monday" }],
        ["returns #N/A when there is no match and no default", { formula: '=SWITCH(A3,1,"Sunday",2,"Monday",3,"Tuesday")', cells: switchCells, expected: err(ErrorType.NA) }],
        ["returns the explicit no-match default", { formula: '=SWITCH(A4,1,"Sunday",2,"Monday",3,"Tuesday","No match")', cells: switchCells, expected: "No match" }],
        ["returns the trailing default when nothing matches", { formula: '=SWITCH(A5,1,"Sunday",7,"Saturday","weekday")', cells: switchCells, expected: "weekday" }],
        ["returns Tuesday for the final page example", { formula: '=SWITCH(A6,1,"Sunday",2,"Monday",3,"Tuesday","No match")', cells: switchCells, expected: "Tuesday" }],
        ["skips an omitted result for an unmatched case", { formula: '=SWITCH(2,1,,2,"two")', expected: "two" }],
      ]);
    });

  describe("NOT - Microsoft Support", () => {
      runCases([
        ["negates the greater-than comparison example", { formula: "=NOT(A2>100)", cells: rangeCheckCells, expected: true }],
        ["returns the message when both negated AND inputs are false", { formula: '=IF(AND(NOT(A2>1),NOT(A2<100)),A2,"The value is out of range")', cells: rangeCheckCells, expected: "The value is out of range" }],
        ["returns A3 when either negated OR input is true", { formula: '=IF(OR(NOT(A3<0),NOT(A3>50)),A3,"The value is out of range")', cells: rangeCheckCells, expected: 100 }],
      ]);
    });

  describe("runtime regression coverage", () => {
    runCases([
      ["evaluates IF true and false branches", { formula: "=IF(TRUE, 1, 2)+IF(FALSE, 1, 2)", expected: 3 }],
      ["resolves localized French IF names", {
        formula: "=SI(VRAI; 1; 2)",
        dialect: frenchDialect,
        context: frenchContext,
        expected: 1,
      }],
      ["evaluates IF condition expressions", {
        formula: "=IF(A1 > 5, A1, 0)",
        cells: { "0,0": 10 },
        expected: 10,
      }],
      ["keeps IF branches lazy for scalar formulas", { formula: "=IF(TRUE, 1, 1/0)+IF(FALSE, 1/0, 2)", expected: 3 }],
      ["returns localized TRUE and FALSE functions", {
        formula: "=TRUE()=VRAI()",
        dialect: frenchDialect,
        context: frenchContext,
        expected: true,
      }],
      ["returns localized FALSE functions", {
        formula: "=FALSE()=FAUX()",
        dialect: frenchDialect,
        context: frenchContext,
        expected: true,
      }],
      ["IFERROR catches errors and preserves non-error values", { formula: "=IFERROR(1/0, 99)+IFERROR(10, 99)+IFERROR(1/0,A1)", expected: 109 }],
      ["IFNA only catches #N/A errors", { formula: "=IFNA(NA(), 99)+IFNA(10, 1/0)+IFNA(NA(), A1)", expected: 109 }],
      ["IFNA propagates non-#N/A errors", { formula: "=IFNA(1/0, 99)", expected: err(ErrorType.DIV0) }],
      ["XOR returns true for an odd number of truthy arguments", { formula: "=XOR(TRUE, FALSE, TRUE)", expected: false }],
      ["XOR coerces numeric arguments", { formula: "=XOR(TRUE, 0, 2)", expected: false }],
      ["XOR returns true when exactly one argument is truthy", { formula: "=XOR(TRUE, FALSE, FALSE)", expected: true }],
      ["AND and OR scan ranges without spilling", {
        formula: "=AND(A1:A3)=FALSE",
        cells: { "0,0": 1, "1,0": 0, "2,0": 2 },
        expected: true,
      }],
      ["OR scans ranges without spilling", {
        formula: "=OR(A1:A3)",
        cells: { "0,0": 1, "1,0": 0, "2,0": 2 },
        expected: true,
      }],
      ["IFS returns first matching branch lazily", { formula: "=IFS(FALSE, 1, 2 < 3, 4, TRUE, 1/0)", expected: 4 }],
      ["IFS returns #N/A when no condition matches", { formula: "=IFS(FALSE, 1, FALSE, 2)", expected: err(ErrorType.NA) }],
      ["SWITCH matches cases, falls back to defaults, and stays lazy", { formula: '=SWITCH(2, 1, "one", 2, "two", 1/0)', expected: "two" }],
      ["SWITCH compares text case-insensitively", { formula: '=SWITCH("Hi", "hi", 1, 0)', expected: 1 }],
      ["SWITCH returns explicit defaults", { formula: '=SWITCH("x", "a", 1, "other")', expected: "other" }],
      ["SWITCH returns #N/A when no case matches and no default is provided", { formula: "=SWITCH(3, 1, 10, 2, 20)", expected: err(ErrorType.NA) }],
    ]);

    runCases([
      ["lifts IF over array conditions and preserves per-cell branch choice", {
        formula: "=IF(A1:A3>0,B1:B3,C1:C3)",
        cells: {
          "0,0": 1,
          "1,0": 0,
          "2,0": 2,
          "0,1": 10,
          "1,1": new SpreadsheetError(ErrorType.VALUE),
          "2,1": 30,
          "0,2": new SpreadsheetError(ErrorType.NA),
          "1,2": 200,
          "2,2": new SpreadsheetError(ErrorType.DIV0),
        },
        expected: matrix([[10], [200], [30]]),
      }],
      ["lifts IF with default false branches", {
        formula: "=IF(A1:A3>0,B1:B3)",
        cells: {
          "0,0": 1,
          "1,0": 0,
          "2,0": 2,
          "0,1": 10,
          "1,1": new SpreadsheetError(ErrorType.VALUE),
          "2,1": 30,
        },
        expected: matrix([[10], [false], [30]]),
      }],
      ["lifts IFERROR over arrays with per-cell error handling", {
        formula: "=IFERROR(A1:A3/B1:B3,C1:C3)",
        cells: {
          "0,0": 6,
          "1,0": 6,
          "2,0": 6,
          "0,1": 2,
          "1,1": 0,
          "2,1": 3,
          "0,2": 100,
          "1,2": 200,
          "2,2": 300,
        },
        expected: matrix([[3], [200], [2]]),
      }],
      ["lifts IFNA over arrays with per-cell #N/A handling", {
        formula: "=IFNA(A1:A3,B1:B3)",
        cells: {
          "0,0": new SpreadsheetError(ErrorType.NA),
          "1,0": new SpreadsheetError(ErrorType.VALUE),
          "2,0": 7,
          "0,1": 100,
          "1,1": 200,
          "2,1": new SpreadsheetError(ErrorType.DIV0),
        },
        expected: matrix([[100], [err(ErrorType.VALUE)], [7]]),
      }],
      ["lifts NOT over arrays and preserves per-cell errors", {
        formula: "=NOT(A1:A4)",
        cells: {
          "0,0": 0,
          "1,0": 1,
          "2,0": null,
          "3,0": new SpreadsheetError(ErrorType.NA),
        },
        expected: matrix([[true], [false], [true], [err(ErrorType.NA)]]),
      }],
      ["lifts IFS over array conditions with per-cell matching", {
        formula: "=IFS(A1:A3>0,B1:B3,C1:C3>0,D1:D3,TRUE,E1:E3)",
        cells: {
          "0,0": 1,
          "1,0": 0,
          "2,0": 0,
          "0,1": 10,
          "1,1": 20,
          "2,1": 30,
          "0,2": new SpreadsheetError(ErrorType.NA),
          "1,2": 1,
          "2,2": 0,
          "0,3": 100,
          "1,3": new SpreadsheetError(ErrorType.DIV0),
          "2,3": 300,
          "0,4": 1000,
          "1,4": 2000,
          "2,4": 3000,
        },
        expected: matrix([[10], [err(ErrorType.DIV0)], [3000]]),
      }],
      ["lifts SWITCH over array expressions and cases with per-cell matching", {
        formula: "=SWITCH(A1:A4,B1:B4,C1:C4,D1:D4,E1:E4,F1:F4)",
        cells: {
          "0,0": "a",
          "1,0": "b",
          "2,0": "c",
          "3,0": "d",
          "0,1": "a",
          "1,1": "x",
          "2,1": "z",
          "3,1": "w",
          "0,2": 10,
          "1,2": 20,
          "2,2": 30,
          "3,2": 40,
          "0,3": new SpreadsheetError(ErrorType.NA),
          "1,3": "b",
          "2,3": "c",
          "3,3": "q",
          "0,4": 100,
          "1,4": new SpreadsheetError(ErrorType.DIV0),
          "2,4": 300,
          "3,4": 400,
          "0,5": 1000,
          "1,5": 2000,
          "2,5": 3000,
          "3,5": 4000,
        },
        expected: matrix([[10], [err(ErrorType.DIV0)], [300], [4000]]),
      }],
      ["returns #VALUE! for mismatched lifted IF shapes", {
        formula: "=IF(A1:A3>0,B1:B2,0)",
        cells: { "0,0": 1, "1,0": 0, "2,0": 2, "0,1": 10, "1,1": 20 },
        expected: err(ErrorType.VALUE),
      }],
      ["returns #VALUE! for mismatched lifted IFERROR shapes", {
        formula: "=IFERROR(A1:A3,B1:B2)",
        cells: { "0,0": 1, "1,0": 0, "2,0": 2, "0,1": 10, "1,1": 20 },
        expected: err(ErrorType.VALUE),
      }],
      ["returns #VALUE! for mismatched lifted IFS shapes", {
        formula: "=IFS(A1:A3>0,B1:B2,TRUE,0)",
        cells: { "0,0": 1, "1,0": 0, "2,0": 2, "0,1": 10, "1,1": 20 },
        expected: err(ErrorType.VALUE),
      }],
      ["returns #VALUE! for mismatched lifted SWITCH shapes", {
        formula: "=SWITCH(A1:A3,B1:B2,1,0)",
        cells: { "0,0": 1, "1,0": 0, "2,0": 2, "0,1": 10, "1,1": 20 },
        expected: err(ErrorType.VALUE),
      }],
    ]);
  });
});
