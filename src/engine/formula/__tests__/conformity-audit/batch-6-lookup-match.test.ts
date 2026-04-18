import { describe, it } from "vitest";
import { ErrorType, err, matrix, runAuditCase, type AuditFormulaCase } from "./harness";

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

describe("conformity audit: batch 6 lookup and match", () => {
  describe("MATCH - Microsoft Support", () => {
    runCases([
      [
        "returns the next-lowest approximate match in ascending data",
        { formula: "=MATCH(39,C2:C5,1)", grid: matchGrid, expected: 2 },
      ],
      [
        "returns the exact match position",
        { formula: "=MATCH(41,C2:C5,0)", grid: matchGrid, expected: 4 },
      ],
      [
        "returns #N/A when descending approximate matching is used on ascending data",
        { formula: "=MATCH(40,C2:C5,-1)", grid: matchGrid, expected: err(ErrorType.NA) },
      ],
    ]);
  });

  describe("VLOOKUP - Microsoft Support", () => {
    runCases([
      [
        "returns the exact match from the visible workbook example",
        {
          formula: "=VLOOKUP(F3,B2:C3,2,FALSE)",
          grid: vlookupGrid,
          expected: "Olivier",
        },
      ],
    ]);
  });

  describe("HLOOKUP - Microsoft Support", () => {
    runCases([
      [
        "returns the exact row match from the worksheet example",
        {
          formula: '=HLOOKUP("Bearings",A1:C4,3,FALSE)',
          grid: hlookupGrid,
          expected: 7,
        },
      ],
      [
        "evaluates the source array-constant example",
        {
          formula: '=HLOOKUP(3,{1,2,3;"a","b","c";"d","e","f"},2,TRUE)',
          expected: "c",
        },
      ],
    ]);
  });

  describe("XMATCH - Microsoft Support", () => {
    runCases([
      [
        "evaluates the exact-match array-constant example",
        {
          formula: "=XMATCH(4,{5,4,3,2,1})",
          expected: 2,
        },
      ],
      [
        "evaluates the nearest-match array-constant example",
        {
          formula: "=XMATCH(4.5,{5,4,3,2,1},1)",
          expected: 1,
        },
      ],
    ]);
  });

  describe("XLOOKUP - Microsoft Support", () => {
    runCases([
      [
        "returns the scalar value from the country code example",
        {
          formula: "=XLOOKUP(F1,B1:B2,D1:D2)",
          grid: xlookupScalarGrid,
          expected: "+55",
        },
      ],
      [
        "returns the visible spill row from the employee example",
        {
          formula: "=XLOOKUP(A2,A5:A6,B5:C6)",
          grid: xlookupSpillGrid,
          expected: matrix([["Dianne Pugh", "Finance"]]),
        },
      ],
      [
        "returns the approximate tax bracket from the income example",
        {
          formula: "=XLOOKUP(E1,B1:B6,A1:A6,0,1,1)",
          grid: xlookupApproxGrid,
          expected: 0.24,
        },
      ],
      [
        "treats an omitted lookup_value as a blank-cell lookup",
        {
          formula: "=XLOOKUP(,A1:A3,B1:B3)",
          grid: xlookupBlankGrid,
          expected: "blank",
        },
      ],
    ]);
  });
});
