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

describe("conformity audit: batch 5 lookup and arrays (array)", () => {
  describe("SEQUENCE - Microsoft Support", () => {
      runCases([
        [
          "returns the documented 4x5 spill",
          {
            formula: "=SEQUENCE(4,5)",
            expected: matrix([
              [1, 2, 3, 4, 5],
              [6, 7, 8, 9, 10],
              [11, 12, 13, 14, 15],
              [16, 17, 18, 19, 20],
            ]),
          },
        ],
      ]);
    });

  describe("TRANSPOSE - Microsoft Support", () => {
      runCases([
        [
          "transposes the month/value table",
          {
            formula: "=TRANSPOSE(A1:B4)",
            grid: transposeGrid,
            expected: matrix([
              ["Jan", "Feb", "Mar", "Apr"],
              [100, 200, 150, 300],
            ]),
          },
        ],
      ]);
    });

  describe("TOCOL - Microsoft Support", () => {
      runCases([
        [
          "flattens the 3x4 name grid into a single column",
          {
            formula: "=TOCOL(A1:D3)",
            grid: namesGrid,
            expected: matrix([
              ["Ben"],
              ["Peter"],
              ["Mary"],
              ["Sam"],
              ["John"],
              ["Hillary"],
              ["Jenny"],
              ["James"],
              ["Agnes"],
              ["Harry"],
              ["Felicity"],
              ["Joe"],
            ]),
          },
        ],
        [
          "materializes blank cells as zero when blanks are not ignored",
          {
            formula: "=TOCOL(A1:B2)",
            grid: blankFlattenGrid,
            expected: matrix([[1], [0], [2], [3]]),
          },
        ],
      ]);
    });

  describe("TOROW - Microsoft Support", () => {
      runCases([
        [
          "flattens the 3x4 name grid into a single row",
          {
            formula: "=TOROW(A1:D3)",
            grid: namesGrid,
            expected: matrix([[
              "Ben",
              "Peter",
              "Mary",
              "Sam",
              "John",
              "Hillary",
              "Jenny",
              "James",
              "Agnes",
              "Harry",
              "Felicity",
              "Joe",
            ]]),
          },
        ],
        [
          "materializes blank cells as zero when blanks are not ignored",
          {
            formula: "=TOROW(A1:B2)",
            grid: blankFlattenGrid,
            expected: matrix([[1, 0, 2, 3]]),
          },
        ],
      ]);
    });

  describe("WRAPROWS - Microsoft Support", () => {
      runCases([
        [
          "wraps the vector into rows of three with x padding",
          {
            formula: '=WRAPROWS(A1:G1,3,"x")',
            grid: wrapGrid,
            expected: matrix([
              ["A", "B", "C"],
              ["D", "E", "F"],
              ["G", "x", "x"],
            ]),
          },
        ],
      ]);
    });

  describe("WRAPCOLS - Microsoft Support", () => {
      runCases([
        [
          "wraps the vector into columns of three with x padding",
          {
            formula: '=WRAPCOLS(A1:G1,3,"x")',
            grid: wrapGrid,
            expected: matrix([
              ["A", "D", "G"],
              ["B", "E", "x"],
              ["C", "F", "x"],
            ]),
          },
        ],
      ]);
    });

  describe("MAKEARRAY - Microsoft Support", () => {
      runCases([
        [
          "builds the multiplication table example",
          {
            formula: "=MAKEARRAY(3,3,LAMBDA(r,c,r*c))",
            expected: matrix([
              [1, 2, 3],
              [2, 4, 6],
              [3, 6, 9],
            ]),
          },
        ],
      ]);
    });

  describe("BYROW - Microsoft Support", () => {
      runCases([
        [
          "returns the row maxima",
          {
            formula: "=BYROW(A1:C2,LAMBDA(array,MAX(array)))",
            grid: lambdaGrid,
            expected: matrix([[3], [6]]),
          },
        ],
      ]);
    });

  describe("BYCOL - Microsoft Support", () => {
      runCases([
        [
          "returns the column maxima",
          {
            formula: "=BYCOL(A1:C2,LAMBDA(array,MAX(array)))",
            grid: lambdaGrid,
            expected: matrix([[4, 5, 6]]),
          },
        ],
      ]);
    });

  describe("MAP - Microsoft Support", () => {
      runCases([
        [
          "squares only values greater than four",
          {
            formula: "=MAP(A1:C2,LAMBDA(a,IF(a>4,a*a,a)))",
            grid: lambdaGrid,
            expected: matrix([
              [1, 2, 3],
              [4, 25, 36],
            ]),
          },
        ],
      ]);
    });

  describe("REDUCE - Microsoft Support", () => {
      runCases([
        [
          "reduces with the source sum-of-squares lambda",
          {
            formula: "=REDUCE(,A1:C2,LAMBDA(a,b,a+b^2))",
            grid: lambdaGrid,
            expected: 91,
          },
        ],
      ]);
    });

  describe("SCAN - Microsoft Support", () => {
      runCases([
        [
          "returns the running product scan",
          {
            formula: "=SCAN(1,A1:C2,LAMBDA(a,b,a*b))",
            grid: lambdaGrid,
            expected: matrix([
              [1, 2, 6],
              [24, 120, 720],
            ]),
          },
        ],
      ]);
    });

  describe("HSTACK - Microsoft Support", () => {
      runCases([
        [
          "appends the two visible blocks horizontally",
          {
            formula: "=HSTACK(A1:C2,E1:G2)",
            grid: stackGrid,
            expected: matrix([
              ["A", "B", "C", "AA", "BB", "CC"],
              ["D", "E", "F", "DD", "EE", "FF"],
            ]),
          },
        ],
        [
          "materializes blank source cells as zero in the stacked output",
          {
            formula: "=HSTACK(A1:B2,D1:D2)",
            grid: stackBlankGrid,
            expected: matrix([
              [1, 0, 4],
              [2, 3, 5],
            ]),
          },
        ],
      ]);
    });

  describe("VSTACK - Microsoft Support", () => {
      runCases([
        [
          "appends the two visible blocks vertically",
          {
            formula: "=VSTACK(A1:C2,E1:G2)",
            grid: stackGrid,
            expected: matrix([
              ["A", "B", "C"],
              ["D", "E", "F"],
              ["AA", "BB", "CC"],
              ["DD", "EE", "FF"],
            ]),
          },
        ],
      ]);
    });

  describe("TAKE - Microsoft Support", () => {
      runCases([
        [
          "returns the last two rows of the 3x3 block",
          {
            formula: "=TAKE(A1:C3,-2)",
            grid: takeDropGrid,
            expected: matrix([
              [4, 5, 6],
              [7, 8, 9],
            ]),
          },
        ],
      ]);
    });

  describe("DROP - Microsoft Support", () => {
      runCases([
        [
          "drops the first two columns",
          {
            formula: "=DROP(A1:C3,,2)",
            grid: takeDropGrid,
            expected: matrix([[3], [6], [9]]),
          },
        ],
      ]);
    });

  describe("CHOOSECOLS - Microsoft Support", () => {
      runCases([
        [
          "projects and repeats the requested columns",
          {
            formula: "=CHOOSECOLS(A1:E6,1,3,5,1)",
            grid: chooseColsGrid,
            expected: matrix([
              [1, 3, 5, 1],
              [6, 8, 10, 6],
              [11, 13, 15, 11],
              [16, 18, 20, 16],
              [21, 23, 25, 21],
              [26, 28, 30, 26],
            ]),
          },
        ],
      ]);
    });

  describe("CHOOSEROWS - Microsoft Support", () => {
      runCases([
        [
          "evaluates the source selector-array example using a cell-range selector",
          {
            formula: "=CHOOSEROWS(A2:B7,D2:D3,5,1)",
            grid: [
              [null, null, null, null],
              [1, 2, null, 1],
              [3, 4, null, 3],
              [5, 6, null, null],
              [7, 8, null, null],
              [9, 10, null, null],
              [11, 12, null, null],
            ],
            expected: matrix([
              [1, 2],
              [5, 6],
              [9, 10],
              [1, 2],
            ]),
          },
        ],
        [
          "rejects inline array-constant selectors (tokenizer gap)",
          {
            formula: "=CHOOSEROWS(A2:B3,{1,3})",
            grid: [
              [null, null],
              [1, 2],
              [3, 4],
            ],
            expected: err(ErrorType.VALUE),
          },
        ],
      ]);
    });

  describe("FILTER - Microsoft Support", () => {
      runCases([
        [
          "returns only the Apple sales rows from the visible table",
          {
            formula: "=FILTER(A5:D9,C5:C9=H1)",
            grid: filterGrid,
            expected: matrix([
              ["East", "Tom", "Apple", 6380],
              ["East", "Fritz", "Apple", 4394],
              ["South", "Sal", "Apple", 1310],
              ["South", "Hector", "Apple", 9814],
            ]),
          },
        ],
        [
          "returns #VALUE! when include contains non-boolean text",
          {
            formula: "=FILTER(A1:B2,C1:C2)",
            grid: filterIncludeTextGrid,
            expected: err(ErrorType.VALUE),
          },
        ],
      ]);
    });

  describe("SORT - Microsoft Support", () => {
      runCases([
        [
          "sorts the region column ascending",
          {
            formula: "=SORT(A1:A16)",
            grid: sortGrid,
            expected: matrix([
              ["East"],
              ["East"],
              ["East"],
              ["East"],
              ["North"],
              ["North"],
              ["North"],
              ["North"],
              ["South"],
              ["South"],
              ["South"],
              ["South"],
              ["West"],
              ["West"],
              ["West"],
              ["West"],
            ]),
          },
        ],
        [
          "uses omitted sort_index and sort_order before by_col",
          {
            formula: "=SORT(A1:B2,,,TRUE)",
            grid: [
              [2, 1],
              ["b", "a"],
            ],
            expected: matrix([
              [1, 2],
              ["a", "b"],
            ]),
          },
        ],
      ]);
    });

  describe("SORTBY - Microsoft Support", () => {
      runCases([
        [
          "sorts the visible name/score table by score",
          {
            formula: "=SORTBY(D1:E8,E1:E8)",
            grid: sortByGrid,
            expected: matrix([
              ["Fritz", 19],
              ["Xi", 19],
              ["Amy", 22],
              ["Srivan", 39],
              ["Tom", 52],
              ["Fred", 65],
              ["Hector", 66],
              ["Sal", 73],
            ]),
          },
        ],
        [
          "sorts by two keys (primary ascending, secondary ascending)",
          {
            formula: "=SORTBY(A1:A4,B1:B4,1,C1:C4,1)",
            grid: [
              ["a", 2, 2],
              ["b", 1, 3],
              ["c", 1, 1],
              ["d", 2, 1],
            ],
            expected: matrix([["c"], ["b"], ["d"], ["a"]]),
          },
        ],
        [
          "uses omitted primary sort_order before a secondary by_array",
          {
            formula: "=SORTBY(A1:A4,B1:B4,,C1:C4,-1)",
            grid: [
              ["a", 1, 1],
              ["b", 1, 3],
              ["c", 2, 1],
              ["d", 2, 3],
            ],
            expected: matrix([["b"], ["a"], ["d"], ["c"]]),
          },
        ],
      ]);
    });

  describe("UNIQUE - Microsoft Support", () => {
      runCases([
        [
          "deduplicates the repeated number list",
          {
            formula: "=UNIQUE(B1:B10)",
            grid: uniqueGrid,
            expected: matrix([[1], [2], [3], [4], [5]]),
          },
        ],
        [
          "returns only values appearing exactly once when exactly_once=TRUE",
          {
            formula: "=UNIQUE(A1:A4,,TRUE)",
            grid: [[1], [2], [2], [3]],
            expected: matrix([[1], [3]]),
          },
        ],
      ]);
    });

  describe("RANDARRAY - Microsoft Support", () => {
      runCases([
        [
          "produces a 3-row dynamic array",
          {
            formula: "=ROWS(RANDARRAY(3))",
            expected: 3,
          },
        ],
        [
          "uses omitted rows before explicit columns",
          {
            formula: "=COLUMNS(RANDARRAY(,3))",
            expected: 3,
          },
        ],
      ]);
    });

  describe("EXPAND - Microsoft Support", () => {
      runCases([
        [
          "pads a 2x2 source to 3x3 with the fill value",
          {
            formula: '=EXPAND(A1:B2,3,3,"x")',
            grid: [
              [1, 2],
              [3, 4],
            ],
            expected: matrix([
              [1, 2, "x"],
              [3, 4, "x"],
              ["x", "x", "x"],
            ]),
          },
        ],
        [
          "uses omitted columns before pad_with",
          {
            formula: '=EXPAND(A1:B2,3,,"x")',
            grid: [
              [1, 2],
              [3, 4],
            ],
            expected: matrix([
              [1, 2],
              [3, 4],
              ["x", "x"],
            ]),
          },
        ],
      ]);
    });

  describe("MUNIT - Microsoft Support", () => {
      runCases([
        [
          "1x1 identity matrix",
          {
            formula: "=MUNIT(1)",
            expected: matrix([[1]]),
          },
        ],
        [
          "3x3 identity matrix has 1s on diagonal and 0s elsewhere",
          {
            formula: "=MUNIT(3)",
            expected: matrix([
              [1, 0, 0],
              [0, 1, 0],
              [0, 0, 1],
            ]),
          },
        ],
        [
          "dimension 0 returns #VALUE!",
          { formula: "=MUNIT(0)", expected: err(ErrorType.VALUE) },
        ],
        [
          "negative dimension returns #VALUE!",
          { formula: "=MUNIT(-1)", expected: err(ErrorType.VALUE) },
        ],
      ]);
    });

  describe("TRIMRANGE - Microsoft Support", () => {
      runCases([
        [
          "trims leading blank rows from a range",
          {
            formula: "=TRIMRANGE(A1:B3)",
            grid: [
              [null, null],
              [1, 2],
              [3, 4],
            ],
            expected: matrix([
              [1, 2],
              [3, 4],
            ]),
          },
        ],
        [
          "trims trailing blank columns from a range",
          {
            formula: "=TRIMRANGE(A1:C2)",
            grid: [
              [1, 2, null],
              [3, 4, null],
            ],
            expected: matrix([
              [1, 2],
              [3, 4],
            ]),
          },
        ],
        [
          "interior blank cells are preserved",
          {
            formula: "=TRIMRANGE(A1:C3)",
            grid: [
              [1, null, 2],
              [null, null, null],
              [3, null, 4],
            ],
            expected: matrix([
              [1, null, 2],
              [null, null, null],
              [3, null, 4],
            ]),
          },
        ],
        [
          "all-blank range returns #REF!",
          {
            formula: "=TRIMRANGE(A1:B2)",
            grid: [
              [null, null],
              [null, null],
            ],
            expected: err(ErrorType.REF),
          },
        ],
        [
          'empty string is treated as non-blank and not trimmed',
          {
            formula: "=TRIMRANGE(A1:B2)",
            grid: [
              [null, null],
              [null, ""],
            ],
            expected: matrix([
              [""],
            ]),
          },
        ],
        [
          "trim_rows=1 trims only leading blank rows",
          {
            formula: "=TRIMRANGE(A1:A3,1,0)",
            grid: [
              [null],
              [1],
              [null],
            ],
            expected: matrix([
              [1],
              [null],
            ]),
          },
        ],
        [
          "trim_cols=2 trims only trailing blank columns",
          {
            formula: "=TRIMRANGE(A1:C1,0,2)",
            grid: [[null, 1, null]],
            expected: matrix([[null, 1]]),
          },
        ],
        [
          "uses omitted trim_rows before trim_cols",
          {
            formula: "=TRIMRANGE(A1:C1,,2)",
            grid: [[null, 1, null]],
            expected: matrix([[null, 1]]),
          },
        ],
      ]);
    });
});
