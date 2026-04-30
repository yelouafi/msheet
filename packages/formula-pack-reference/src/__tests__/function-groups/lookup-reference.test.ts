import { describe, it } from "vitest";
import { ErrorType, err, matrix, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

const matchGrid = [
  [null, "Product", "Count"],
  [null, "Bananas", 25],
  [null, "Oranges", 38],
  [null, "Apples", 40],
  [null, "Pears", 41],
];

const vlookupGrid = [
  [null, null, null, null, null, null],
  [null, "Fontana", "Olivier", null, null, null],
  [null, "Dior", "Charlotte", null, null, "Fontana"],
];

const hlookupGrid = [
  ["Axles", "Bearings", "Bolts"],
  [4, 4, 9],
  [5, 7, 10],
  [6, 8, 11],
];

const xlookupScalarGrid = [
  [null, "Brazil", null, "+55", null, "Brazil"],
  [null, "France", null, "+33", null, null],
];

const xlookupSpillGrid = [
  [null, null, null, null],
  [8389, null, null, null],
  [null, null, null, null],
  [null, null, null, null],
  [8389, "Dianne Pugh", "Finance", null],
  [8390, "Theo Long", "Sales", null],
];

const xlookupApproxGrid = [
  [0.1, 9700, null, null, 46523],
  [0.22, 39475, null, null, null],
  [0.24, 84200, null, null, null],
  [0.32, 160726, null, null, null],
  [0.35, 204100, null, null, null],
  [0.37, 510300, null, null, null],
];

const xlookupBlankGrid = [
  [null, "blank"],
  [1, "one"],
  [2, "two"],
];

const vlookupErrorGrid = [
  ["x", 1],
  ["y", 2],
];

const xlookupShapeGrid = [
  ["a", "a", "r1", "s1"],
  [null, "b", "r2", "s2"],
  [null, "c", "r3", "s3"],
];

const xlookupIfNotFoundGrid = [
  ["a", 1],
  ["b", 2],
];

const xmatchSortedGrid = [[10], [20], [30], [40], [50]];

const xmatchWildcardGrid = [["cat"], ["dog"], ["bat"]];

const lookupNumericGrid = [
  [10, "a"],
  [20, "b"],
  [30, "c"],
  [40, "d"],
  [50, "e"],
];

const lookupTextGrid = [
  ["Alpha", 1],
  ["Beta", 2],
  ["Gamma", 3],
  ["Omega", 4],
];

const lookupMismatchGrid = [
  [10, "a"],
  [20, "b"],
  [30, null],
];

describe("conformity audit: batch 6 lookup and match (reference)", () => {
  describe("LOOKUP - Microsoft Support", () => {
      runCases([
        [
          "returns the mapped value for the largest entry less than or equal to the lookup value",
          {
            formula: "=LOOKUP(35,A1:A5,B1:B5)",
            grid: lookupNumericGrid,
            expected: "c",
          },
        ],
        [
          "returns #N/A when the lookup value is smaller than the first entry",
          {
            formula: "=LOOKUP(5,A1:A5,B1:B5)",
            grid: lookupNumericGrid,
            expected: err(ErrorType.NA),
          },
        ],
        [
          "supports sorted text lookup in vector form",
          {
            formula: '=LOOKUP("Gamma",A1:A4,B1:B4)',
            grid: lookupTextGrid,
            expected: 3,
          },
        ],
        [
          "returns the last-column value in array form when the array is taller than it is wide",
          {
            formula: "=LOOKUP(35,A1:B5)",
            grid: lookupNumericGrid,
            expected: "c",
          },
        ],
        [
          "returns #N/A when result_vector does not match lookup_vector size",
          {
            formula: "=LOOKUP(20,A1:A3,B1:B2)",
            grid: lookupMismatchGrid,
            expected: err(ErrorType.NA),
          },
        ],
      ]);
    });

  describe("FORMULATEXT - Microsoft Support", () => {
      runCases([
        [
          "returns the exact stored formula text including the leading equals sign",
          {
            formula: "=FORMULATEXT(A1)",
            cells: { "0,0": 3 },
            context: {
              cellInputs: {
                "0,0": "=1+2",
              },
            },
            expected: "=1+2",
          },
        ],
        [
          "uses the top-left cell when the reference spans multiple cells",
          {
            formula: "=FORMULATEXT(A1:B1)",
            cells: { "0,0": 3, "0,1": 7 },
            context: {
              cellInputs: {
                "0,0": "=1+2",
                "0,1": "=3+4",
              },
            },
            expected: "=1+2",
          },
        ],
        [
          "returns #N/A when the referenced cell does not contain a formula",
          {
            formula: "=FORMULATEXT(A1)",
            cells: { "0,0": 42 },
            expected: err(ErrorType.NA),
          },
        ],
        [
          "returns #VALUE! for a non-reference argument",
          {
            formula: '=FORMULATEXT("not a ref")',
            expected: err(ErrorType.VALUE),
          },
        ],
        [
          "accepts a reference-returning INDIRECT expression",
          {
            formula: '=FORMULATEXT(INDIRECT("A1"))',
            cells: { "0,0": 3 },
            context: {
              cellInputs: {
                "0,0": "=1+2",
              },
            },
            expected: "=1+2",
          },
        ],
      ]);
    });
});
