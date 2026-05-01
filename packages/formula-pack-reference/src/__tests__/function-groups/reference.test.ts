import { describe, it } from "vitest";
import { ErrorType, err, matrix, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

const chooseGrid = [[null], [23], [45], [12], [10]];
const rowColumnGrid = [
  [null, null, null, null],
  [null, null, null, null],
];
const indexGrid = [
  ["Apples", "Lemons"],
  ["Bananas", "Pears"],
];
const transposeGrid = [
  ["Jan", 100],
  ["Feb", 200],
  ["Mar", 150],
  ["Apr", 300],
];
const namesGrid = [
  ["Ben", "Peter", "Mary", "Sam"],
  ["John", "Hillary", "Jenny", "James"],
  ["Agnes", "Harry", "Felicity", "Joe"],
];
const wrapGrid = [["A", "B", "C", "D", "E", "F", "G"]];
const lambdaGrid = [
  [1, 2, 3],
  [4, 5, 6],
];
const stackGrid = [
  ["A", "B", "C", null, "AA", "BB", "CC"],
  ["D", "E", "F", null, "DD", "EE", "FF"],
];
const takeDropGrid = [
  [1, 2, 3],
  [4, 5, 6],
  [7, 8, 9],
];
const chooseColsGrid = [
  [1, 2, 3, 4, 5],
  [6, 7, 8, 9, 10],
  [11, 12, 13, 14, 15],
  [16, 17, 18, 19, 20],
  [21, 22, 23, 24, 25],
  [26, 27, 28, 29, 30],
];
const filterGrid = [
  [null, null, null, null, null, null, null, "Apple"],
  [null, null, null, null, null, null, null, null],
  [null, null, null, null, null, null, null, null],
  [null, null, null, null, null, null, null, null],
  ["East", "Tom", "Apple", 6380, null, null, null, null],
  ["East", "Fritz", "Apple", 4394, null, null, null, null],
  ["West", "Ana", "Orange", 1000, null, null, null, null],
  ["South", "Sal", "Apple", 1310, null, null, null, null],
  ["South", "Hector", "Apple", 9814, null, null, null, null],
];
const sortGrid = [
  ["East"],
  ["West"],
  ["North"],
  ["South"],
  ["East"],
  ["West"],
  ["North"],
  ["South"],
  ["East"],
  ["West"],
  ["North"],
  ["South"],
  ["East"],
  ["West"],
  ["North"],
  ["South"],
];
const sortByGrid = [
  [null, null, null, "Tom", 52],
  [null, null, null, "Fred", 65],
  [null, null, null, "Amy", 22],
  [null, null, null, "Sal", 73],
  [null, null, null, "Fritz", 19],
  [null, null, null, "Srivan", 39],
  [null, null, null, "Xi", 19],
  [null, null, null, "Hector", 66],
];
const uniqueGrid = [
  [null, 1],
  [null, 1],
  [null, 2],
  [null, 2],
  [null, 3],
  [null, 3],
  [null, 4],
  [null, 4],
  [null, 5],
  [null, 5],
];

const blankFlattenGrid = [
  [1, null],
  [2, 3],
];

const stackBlankGrid = [
  [1, null, null, 4],
  [2, 3, null, 5],
];

const filterIncludeTextGrid = [
  [1, 2, "yes"],
  [3, 4, false],
];

describe("conformity audit: batch 5 lookup and arrays (reference)", () => {
  describe("CHOOSE - Microsoft Support", () => {
      runCases([
        [
          "returns a reference that can be consumed by SUM",
          { formula: "=SUM(A2:CHOOSE(2,A3,A4,A5))", grid: chooseGrid, expected: 80 },
        ],
        [
          "broadcasts an array-valued index_num over scalar choices",
          { formula: '=CHOOSE({1,2},"a","b")', expected: matrix([["a", "b"]]) },
        ],
        [
          "returns the width of an array-valued index_num result",
          { formula: '=COLUMNS(CHOOSE({1,2},"a","b"))', expected: 2 },
        ],
        [
          "combines range choices selected by a horizontal index array",
          {
            formula: "=CHOOSE({1,2},A1:A2,B1:B2)",
            cells: { "0,0": 1, "1,0": 2, "0,1": 10, "1,1": 20 },
            expected: matrix([[1, 10], [2, 20]]),
          },
        ],
      ]);
    });

  describe("ROW - Microsoft Support", () => {
      runCases([
        ["returns the row number of a single reference", { formula: "=ROW(C10)", expected: 10 }],
        ["returns the full vertical array for a multi-cell reference", { formula: "=ROW(B2:B4)", expected: matrix([[2], [3], [4]]) }],
      ]);
    });

  describe("ROWS - Microsoft Support", () => {
      runCases([
        ["counts rows in the source-shaped range", { formula: "=ROWS(A1:C2)", grid: rowColumnGrid, expected: 2 }],
      ]);
    });

  describe("COLUMN - Microsoft Support", () => {
      runCases([
        ["returns the column number of a single reference", { formula: "=COLUMN(B13)", expected: 2 }],
        ["returns the full horizontal array for a multi-cell reference", { formula: "=COLUMN(B2:D2)", expected: matrix([[2, 3, 4]]) }],
      ]);
    });

  describe("COLUMNS - Microsoft Support", () => {
      runCases([
        ["counts columns in the source-shaped range", { formula: "=COLUMNS(A1:C2)", grid: rowColumnGrid, expected: 3 }],
      ]);
    });

  describe("INDEX - Microsoft Support", () => {
      runCases([
        ["returns Pears from the 2x2 lookup table", { formula: "=INDEX(A1:B2,2,2)", grid: indexGrid, expected: "Pears" }],
        ["returns #REF! for a negative row index", { formula: "=INDEX(A1:B2,-1,1)", grid: indexGrid, expected: err(ErrorType.REF) }],
        ["supports array-form indexing over a computed array", { formula: "=INDEX(SEQUENCE(2,2),2,1)", expected: 3 }],
      ]);
    });

  describe("OFFSET - Microsoft Support", () => {
      runCases([
        [
          "returns the single cell offset 3 rows and 1 column from A1",
          {
            formula: "=OFFSET(A1,3,1,1,1)",
            grid: [
              [null, null],
              [null, null],
              [null, null],
              [null, 42],
            ],
            expected: 42,
          },
        ],
        [
          "uses omitted height before explicit width",
          {
            formula: "=SUM(OFFSET(A1,0,0,,2))",
            grid: [[1, 2]],
            expected: 3,
          },
        ],
      ]);
    });

  describe("INDIRECT - Microsoft Support", () => {
      runCases([
        [
          "resolves a text reference to A1",
          {
            formula: '=INDIRECT("A1")',
            cells: { "0,0": 42 },
            expected: 42,
          },
        ],
        [
          "resolves an R1C1 reference when a1=FALSE",
          {
            formula: '=INDIRECT("R1C1",FALSE)',
            cells: { "0,0": 42 },
            expected: 42,
          },
        ],
        [
          "returns an R1C1 range reference when a1=FALSE",
          {
            formula: '=SUM(INDIRECT("R1C1:R2C2",FALSE))',
            cells: { "0,0": 1, "0,1": 2, "1,0": 3, "1,1": 4 },
            expected: 10,
          },
        ],
        [
          "resolves a relative R1C1 reference from the current cell",
          {
            formula: '=INDIRECT("R[-1]C[-1]",FALSE)',
            cells: { "1,1": 99 },
            context: { currentCell: { row: 2, col: 2 } },
            expected: 99,
          },
        ],
      ]);
    });

  describe("ADDRESS - Microsoft Support", () => {
      runCases([
        [
          "returns absolute A1-style address for row 1, col 1 (default abs_num=1)",
          { formula: "=ADDRESS(1,1)", expected: "$A$1" },
        ],
        [
          "abs_num=2: absolute row, relative column",
          { formula: "=ADDRESS(2,3,2)", expected: "C$2" },
        ],
        [
          "abs_num=3: relative row, absolute column",
          { formula: "=ADDRESS(2,3,3)", expected: "$C2" },
        ],
        [
          "abs_num=4: fully relative address",
          { formula: "=ADDRESS(2,3,4)", expected: "C2" },
        ],
        [
          "R1C1 style absolute (a1=FALSE)",
          { formula: "=ADDRESS(2,3,1,FALSE)", expected: "R2C3" },
        ],
        [
          "R1C1 style relative row and col (abs_num=4, a1=FALSE)",
          { formula: "=ADDRESS(2,3,4,FALSE)", expected: "R[2]C[3]" },
        ],
        [
          "R1C1 style absolute row, relative col (abs_num=2, a1=FALSE)",
          { formula: "=ADDRESS(2,3,2,FALSE)", expected: "R2C[3]" },
        ],
        [
          "R1C1 style relative row, absolute col (abs_num=3, a1=FALSE)",
          { formula: "=ADDRESS(2,3,3,FALSE)", expected: "R[2]C3" },
        ],
        [
          "prepends a simple sheet name without quotes",
          { formula: '=ADDRESS(1,1,1,TRUE,"Sheet2")', expected: "Sheet2!$A$1" },
        ],
        [
          "uses omitted abs_num and a1 before sheet_text",
          { formula: '=ADDRESS(1,1,,,"Sheet2")', expected: "Sheet2!$A$1" },
        ],
        [
          "quotes sheet name containing spaces",
          { formula: '=ADDRESS(1,1,1,TRUE,"My Sheet")', expected: "'My Sheet'!$A$1" },
        ],
        [
          "column 27 maps to AA",
          { formula: "=ADDRESS(1,27)", expected: "$AA$1" },
        ],
        [
          "invalid abs_num 0 returns #VALUE!",
          { formula: "=ADDRESS(1,1,0)", expected: err(ErrorType.VALUE) },
        ],
        [
          "invalid abs_num 5 returns #VALUE!",
          { formula: "=ADDRESS(1,1,5)", expected: err(ErrorType.VALUE) },
        ],
        [
          "row 0 returns #VALUE!",
          { formula: "=ADDRESS(0,1)", expected: err(ErrorType.VALUE) },
        ],
        [
          "col 0 returns #VALUE!",
          { formula: "=ADDRESS(1,0)", expected: err(ErrorType.VALUE) },
        ],
      ]);
    });
});
