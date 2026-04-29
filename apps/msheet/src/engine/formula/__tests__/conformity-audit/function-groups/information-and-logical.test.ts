import { describe, it } from "vitest";
import { SpreadsheetError } from "../../../../core/errors";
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

describe("conformity audit: batch 3 information and logical", () => {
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
      ["treats a blank fallback cell as an empty string", { formula: "=IFERROR(1/0,A1)", cells: {}, expected: "" }],
    ]);
  });

  describe("IFNA - Microsoft Support", () => {
    runCases([
      ["returns the value when no #N/A occurs", { formula: '=IFNA(1+1,"missing")', expected: 2 }],
      ["returns the fallback when value is #N/A", { formula: '=IFNA(NA(),"missing")', expected: "missing" }],
      ["propagates non-#N/A errors instead of replacing them", { formula: '=IFNA(1/0,"missing")', expected: err(ErrorType.DIV0) }],
      ["treats a blank fallback cell as an empty string", { formula: "=IFNA(NA(),A1)", cells: {}, expected: "" }],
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
      ["returns #VALUE! when a logical_test is not TRUE or FALSE", { formula: '=IFS(0,"zero",TRUE,"fallback")', expected: err(ErrorType.VALUE) }],
    ]);
  });

  describe("SWITCH - Microsoft Support", () => {
    runCases([
      ["maps a weekday number to Monday", { formula: '=SWITCH(WEEKDAY(A2),1,"Sunday",2,"Monday",3,"Tuesday","No match")', cells: switchCells, expected: "Monday" }],
      ["returns #N/A when there is no match and no default", { formula: '=SWITCH(A3,1,"Sunday",2,"Monday",3,"Tuesday")', cells: switchCells, expected: err(ErrorType.NA) }],
      ["returns the explicit no-match default", { formula: '=SWITCH(A4,1,"Sunday",2,"Monday",3,"Tuesday","No match")', cells: switchCells, expected: "No match" }],
      ["returns the trailing default when nothing matches", { formula: '=SWITCH(A5,1,"Sunday",7,"Saturday","weekday")', cells: switchCells, expected: "weekday" }],
      ["returns Tuesday for the final page example", { formula: '=SWITCH(A6,1,"Sunday",2,"Monday",3,"Tuesday","No match")', cells: switchCells, expected: "Tuesday" }],
    ]);
  });

  describe("NOT - Microsoft Support", () => {
    runCases([
      ["negates the greater-than comparison example", { formula: "=NOT(A2>100)", cells: rangeCheckCells, expected: true }],
      ["returns the message when both negated AND inputs are false", { formula: '=IF(AND(NOT(A2>1),NOT(A2<100)),A2,"The value is out of range")', cells: rangeCheckCells, expected: "The value is out of range" }],
      ["returns A3 when either negated OR input is true", { formula: '=IF(OR(NOT(A3<0),NOT(A3>50)),A3,"The value is out of range")', cells: rangeCheckCells, expected: 100 }],
    ]);
  });
});
