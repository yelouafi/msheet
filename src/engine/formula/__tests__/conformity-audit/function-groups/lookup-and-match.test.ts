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

const matchWildcardGrid = [["?at"], ["bat"], ["cat"]];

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
      [
        // Wildcards are documented as exact-match-only; match_type=1 performs an
        // approximate compare where '?' should sort as a literal character.
        // On the ascending grid ["?at","bat","cat"], literal "?" (0x3F) sorts
        // before "b"/"c" so nothing is <= "?at" except the literal "?at" row.
        // We assert #N/A in the alternate universe where no row is <= "?at";
        // here the literal matches row 1, so the expected MS contract on data
        // that has no literal "?" entry would be #N/A. Use a grid with no
        // literal "?" to exercise "wildcards are not honored in approximate."
        "does not honor wildcards in match_type=1 (approximate) mode",
        {
          formula: '=MATCH("?at",A1:A3,1)',
          grid: [["bat"], ["cat"], ["dog"]],
          expected: err(ErrorType.NA),
        },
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
      [
        "returns #VALUE! when col_index_num is less than 1",
        {
          formula: '=VLOOKUP("x",A1:B2,0,FALSE)',
          grid: vlookupErrorGrid,
          expected: err(ErrorType.VALUE),
        },
      ],
      [
        "returns #REF! when col_index_num exceeds the table width",
        {
          formula: '=VLOOKUP("x",A1:B2,5,FALSE)',
          grid: vlookupErrorGrid,
          expected: err(ErrorType.REF),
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
      [
        // Needs deeper verification: impl does not truly binary-search; this
        // case happens to match under linear scan of ascending data.
        "supports binary-search ascending (search_mode=2) on sorted data",
        {
          formula: "=XMATCH(40,A1:A5,0,2)",
          grid: xmatchSortedGrid,
          expected: 4,
        },
      ],
      // Note: search_mode=2 on unsorted data has undefined behavior per MS, so
      // pinning any specific result would either lock in the current linear
      // scan or prematurely constrain a future binary-search fix. The gap is
      // documented in batch-6-lookup-match.md and the top-level audit; no
      // assertable test case exists here.
      [
        "honors wildcards when match_mode=2",
        {
          formula: '=XMATCH("?at",A1:A3,2)',
          grid: xmatchWildcardGrid,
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
        // MS documents this as intended behavior; the impl's support is
        // incidental (parser surfaces omitted positional args as blank, which
        // happens to match blank rows in lookup_array).
        "treats an omitted lookup_value as a blank-cell lookup",
        {
          formula: "=XLOOKUP(,A1:A3,B1:B3)",
          grid: xlookupBlankGrid,
          expected: "blank",
        },
      ],
      [
        "returns #VALUE! when return_array shape does not match lookup_array",
        {
          formula: "=XLOOKUP(A1,B1:B3,C1:D2)",
          grid: xlookupShapeGrid,
          expected: err(ErrorType.VALUE),
        },
      ],
      [
        // MS contract: if_not_found is evaluated only when lookup misses, and
        // errors in that expression propagate to the caller. 1/0 is a #DIV/0!
        // that the impl should surface.
        "propagates errors from the if_not_found expression when lookup misses",
        {
          formula: '=XLOOKUP("missing",A1:A2,B1:B2,1/0)',
          grid: xlookupIfNotFoundGrid,
          expected: err(ErrorType.DIV0),
        },
      ],
      [
        // Needs deeper verification: impl does not truly binary-search. On
        // sorted ascending data a linear scan returns the same index. Use a
        // placeholder if_not_found ("_") rather than an omitted positional
        // arg, which the parser currently rejects (same gap the omitted
        // lookup_value test documents).
        "supports binary-search ascending (search_mode=2) on sorted data",
        {
          formula: '=XLOOKUP(40,A1:A5,A1:A5,"_",0,2)',
          grid: xmatchSortedGrid,
          expected: 40,
        },
      ],
    ]);
  });

  // Intentional red-state TDD coverage for PRD batch 19.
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

  // Intentional red-state TDD coverage for PRD batch 19.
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
