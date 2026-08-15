import { describe, it } from "vitest";
import { err, approx, runAuditCase, type AuditFormulaCase, ErrorType } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 12 statistics core", () => {
  // ---------------------------------------------------------------------------
  // AVERAGEA
  // ---------------------------------------------------------------------------
  describe("AVERAGEA", () => {
    runCases([
      [
        "direct boolean TRUE coerces to 1",
        { formula: "=AVERAGEA(TRUE,3,5)", expected: 3 },
      ],
      [
        "direct boolean FALSE coerces to 0",
        { formula: "=AVERAGEA(FALSE,4)", expected: 2 },
      ],
      [
        "referenced boolean TRUE counts as 1",
        {
          formula: "=AVERAGEA(A1:A3)",
          grid: [[1], [2], [true]],
          expected: approx(4 / 3),
        },
      ],
      [
        "referenced text counts as 0",
        {
          formula: "=AVERAGEA(A1:A3)",
          grid: [[2], [4], ["text"]],
          expected: 2,
        },
      ],
      [
        "empty cells are ignored in average calculation",
        {
          formula: "=AVERAGEA(A1:A3)",
          grid: [[10], [null], [20]],
          expected: 15,
        },
      ],
      [
        "no non-empty values returns #DIV/0!",
        {
          formula: "=AVERAGEA(A1:A2)",
          grid: [[null], [null]],
          expected: err(ErrorType.DIV0),
        },
      ],
    ]);
  });

  // ---------------------------------------------------------------------------
  // MAXA
  // ---------------------------------------------------------------------------
  describe("MAXA", () => {
    runCases([
      [
        "direct boolean TRUE coerces to 1",
        { formula: "=MAXA(TRUE,0.5)", expected: 1 },
      ],
      [
        "direct boolean FALSE coerces to 0",
        { formula: "=MAXA(FALSE,0.5)", expected: 0.5 },
      ],
      [
        "referenced boolean TRUE counts as 1",
        {
          formula: "=MAXA(A1:A3)",
          grid: [[0.5], [true], [0.3]],
          expected: 1,
        },
      ],
      [
        "referenced text counts as 0 and can be the max",
        {
          formula: "=MAXA(A1:A3)",
          grid: [[-5], ["hello"], [-3]],
          expected: 0,
        },
      ],
      [
        "empty range returns 0",
        {
          formula: "=MAXA(A1:A2)",
          grid: [[null], [null]],
          expected: 0,
        },
      ],
    ]);
  });

  // ---------------------------------------------------------------------------
  // MINA
  // ---------------------------------------------------------------------------
  describe("MINA", () => {
    runCases([
      [
        "direct boolean FALSE coerces to 0",
        { formula: "=MINA(FALSE,3)", expected: 0 },
      ],
      [
        "referenced boolean FALSE counts as 0 and is the minimum",
        {
          formula: "=MINA(A1:A3)",
          grid: [[2], [3], [false]],
          expected: 0,
        },
      ],
      [
        "referenced text counts as 0",
        {
          formula: "=MINA(A1:A3)",
          grid: [[5], ["text"], [3]],
          expected: 0,
        },
      ],
      [
        "empty range returns 0",
        {
          formula: "=MINA(A1:A2)",
          grid: [[null], [null]],
          expected: 0,
        },
      ],
    ]);
  });

  // ---------------------------------------------------------------------------
  // MAXIFS
  // ---------------------------------------------------------------------------
  describe("MAXIFS", () => {
    runCases([
      [
        "returns max where criteria match",
        {
          formula: "=MAXIFS(A1:A4,B1:B4,\"A\")",
          grid: [
            [10, "A"],
            [20, "B"],
            [30, "A"],
            [5, "B"],
          ],
          expected: 30,
        },
      ],
      [
        "wildcard criterion matches",
        {
          formula: "=MAXIFS(A1:A3,B1:B3,\"A*\")",
          grid: [
            [10, "Apple"],
            [20, "Banana"],
            [30, "Apricot"],
          ],
          expected: 30,
        },
      ],
      [
        "no match returns 0",
        {
          formula: "=MAXIFS(A1:A3,B1:B3,\"Z\")",
          grid: [
            [10, "A"],
            [20, "B"],
            [30, "C"],
          ],
          expected: 0,
        },
      ],
      [
        "shape mismatch returns #VALUE!",
        {
          formula: "=MAXIFS(A1:A3,B1:B2,\"A\")",
          grid: [
            [10, "A"],
            [20, "B"],
            [30, "C"],
          ],
          expected: err(ErrorType.VALUE),
        },
      ],
      [
        "multiple criteria all match required",
        {
          formula: "=MAXIFS(A1:A4,B1:B4,\"A\",C1:C4,\">5\")",
          grid: [
            [10, "A", 3],
            [20, "A", 10],
            [30, "B", 10],
            [25, "A", 8],
          ],
          expected: 25,
        },
      ],
      [
        "omitted criteria argument is treated as zero",
        {
          formula: '=MAXIFS(C1:C3,A1:A3,"A",B1:B3,)',
          grid: [["A", 0, 10], ["A", 1, 20], ["B", 0, 30]],
          expected: 10,
        },
      ],
    ]);
  });

  // ---------------------------------------------------------------------------
  // MINIFS
  // ---------------------------------------------------------------------------
  describe("MINIFS", () => {
    runCases([
      [
        "returns min where criteria match",
        {
          formula: "=MINIFS(A1:A4,B1:B4,\"A\")",
          grid: [
            [10, "A"],
            [20, "B"],
            [30, "A"],
            [5, "A"],
          ],
          expected: 5,
        },
      ],
      [
        "no match returns 0",
        {
          formula: "=MINIFS(A1:A3,B1:B3,\"Z\")",
          grid: [
            [10, "A"],
            [20, "B"],
            [30, "C"],
          ],
          expected: 0,
        },
      ],
      [
        "shape mismatch returns #VALUE!",
        {
          formula: "=MINIFS(A1:A3,B1:B2,\"A\")",
          grid: [
            [10, "A"],
            [20, "B"],
            [30, "C"],
          ],
          expected: err(ErrorType.VALUE),
        },
      ],
      [
        "wildcard criterion matches",
        {
          formula: "=MINIFS(A1:A3,B1:B3,\"A*\")",
          grid: [
            [10, "Apple"],
            [5, "Apricot"],
            [30, "Banana"],
          ],
          expected: 5,
        },
      ],
      [
        "omitted criteria argument is treated as zero",
        {
          formula: '=MINIFS(C1:C3,A1:A3,"A",B1:B3,)',
          grid: [["A", 0, 10], ["A", 1, 20], ["B", 0, 30]],
          expected: 10,
        },
      ],
    ]);
  });

  // ---------------------------------------------------------------------------
  // MEDIAN
  // ---------------------------------------------------------------------------
  describe("MEDIAN", () => {
    runCases([
      [
        "odd count - returns middle value",
        { formula: "=MEDIAN(1,3,5,7,9)", expected: 5 },
      ],
      [
        "even count - returns average of two middle values",
        { formula: "=MEDIAN(1,2,3,4)", expected: 2.5 },
      ],
      [
        "single value",
        { formula: "=MEDIAN(42)", expected: 42 },
      ],
      [
        "referenced range odd count",
        {
          formula: "=MEDIAN(A1:A5)",
          grid: [[3], [1], [4], [1], [5]],
          expected: 3,
        },
      ],
      [
        "referenced range even count",
        {
          formula: "=MEDIAN(A1:A4)",
          grid: [[10], [20], [30], [40]],
          expected: 25,
        },
      ],
      [
        "no numeric data returns #NUM!",
        {
          formula: "=MEDIAN(A1:A2)",
          grid: [[null], [null]],
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "text and booleans in ranges are ignored",
        {
          formula: "=MEDIAN(A1:A4)",
          grid: [[10], [true], ["text"], [20]],
          expected: 15,
        },
      ],
    ]);
  });

  // ---------------------------------------------------------------------------
  // LARGE
  // ---------------------------------------------------------------------------
  describe("LARGE", () => {
    runCases([
      [
        "k=1 returns largest value",
        {
          formula: "=LARGE(A1:A5,1)",
          grid: [[3], [1], [4], [1], [5]],
          expected: 5,
        },
      ],
      [
        "k=2 returns second largest",
        {
          formula: "=LARGE(A1:A5,2)",
          grid: [[3], [1], [4], [1], [5]],
          expected: 4,
        },
      ],
      [
        "k equals count returns smallest",
        {
          formula: "=LARGE(A1:A3,3)",
          grid: [[10], [20], [30]],
          expected: 10,
        },
      ],
      [
        "k out of range returns #NUM!",
        {
          formula: "=LARGE(A1:A3,4)",
          grid: [[10], [20], [30]],
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "k=0 returns #NUM!",
        {
          formula: "=LARGE(A1:A3,0)",
          grid: [[10], [20], [30]],
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "non-integer k is truncated",
        {
          formula: "=LARGE(A1:A3,1.9)",
          grid: [[10], [20], [30]],
          expected: 30,
        },
      ],
    ]);
  });

  // ---------------------------------------------------------------------------
  // SMALL
  // ---------------------------------------------------------------------------
  describe("SMALL", () => {
    runCases([
      [
        "k=1 returns smallest value",
        {
          formula: "=SMALL(A1:A5,1)",
          grid: [[3], [1], [4], [1], [5]],
          expected: 1,
        },
      ],
      [
        "k=2 returns second smallest",
        {
          formula: "=SMALL(A1:A5,2)",
          grid: [[3], [1], [4], [1], [5]],
          expected: 1,
        },
      ],
      [
        "k equals count returns largest",
        {
          formula: "=SMALL(A1:A3,3)",
          grid: [[10], [20], [30]],
          expected: 30,
        },
      ],
      [
        "k out of range returns #NUM!",
        {
          formula: "=SMALL(A1:A3,4)",
          grid: [[10], [20], [30]],
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "k=0 returns #NUM!",
        {
          formula: "=SMALL(A1:A3,0)",
          grid: [[10], [20], [30]],
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "non-integer k is truncated",
        {
          formula: "=SMALL(A1:A3,2.9)",
          grid: [[10], [20], [30]],
          expected: 20,
        },
      ],
    ]);
  });

  // ---------------------------------------------------------------------------
  // MODE / MODE.SNGL
  // ---------------------------------------------------------------------------
  describe("MODE", () => {
    runCases([
      [
        "clear mode - returns most frequent value",
        { formula: "=MODE(1,2,2,3)", expected: 2 },
      ],
      [
        "no duplicates returns #N/A",
        { formula: "=MODE(1,2,3)", expected: err(ErrorType.NA) },
      ],
      [
        "empty range returns #N/A",
        {
          formula: "=MODE(A1:A2)",
          grid: [[null], [null]],
          expected: err(ErrorType.NA),
        },
      ],
      [
        "tie behavior - returns first encountered value",
        { formula: "=MODE(1,1,2,2,3)", expected: 1 },
      ],
      [
        "text and booleans in ranges ignored",
        {
          formula: "=MODE(A1:A4)",
          grid: [[1], [true], ["text"], [1]],
          expected: 1,
        },
      ],
    ]);
  });

  describe("MODE.SNGL", () => {
    runCases([
      [
        "returns same result as MODE for clear mode",
        { formula: "=MODE.SNGL(3,1,3,2)", expected: 3 },
      ],
      [
        "no duplicates returns #N/A",
        { formula: "=MODE.SNGL(1,2,3)", expected: err(ErrorType.NA) },
      ],
    ]);
  });

  // ---------------------------------------------------------------------------
  // RANK / RANK.EQ
  // ---------------------------------------------------------------------------
  describe("RANK", () => {
    runCases([
      [
        "descending rank (default) - largest is rank 1",
        {
          formula: "=RANK(A2,A1:A5)",
          grid: [[10], [20], [30], [40], [50]],
          expected: 4,
        },
      ],
      [
        "ascending rank - smallest is rank 1",
        {
          formula: "=RANK(A2,A1:A5,1)",
          grid: [[10], [20], [30], [40], [50]],
          expected: 2,
        },
      ],
      [
        "tied values get the same rank",
        {
          formula: "=RANK(A1,A1:A4)",
          grid: [[10], [20], [10], [30]],
          expected: 3,
        },
      ],
      [
        "number not in range returns #N/A",
        {
          formula: "=RANK(99,A1:A3)",
          grid: [[10], [20], [30]],
          expected: err(ErrorType.NA),
        },
      ],
      [
        "order argument errors are propagated",
        {
          formula: "=RANK(10,A1:A3,1/0)",
          grid: [[10], [20], [30]],
          expected: err(ErrorType.DIV0),
        },
      ],
    ]);
  });

  describe("RANK.EQ", () => {
    runCases([
      [
        "descending - same as RANK",
        {
          formula: "=RANK.EQ(A3,A1:A5)",
          grid: [[10], [20], [30], [40], [50]],
          expected: 3,
        },
      ],
      [
        "ascending order",
        {
          formula: "=RANK.EQ(A3,A1:A5,1)",
          grid: [[10], [20], [30], [40], [50]],
          expected: 3,
        },
      ],
      [
        "number not in range returns #N/A",
        {
          formula: "=RANK.EQ(99,A1:A3)",
          grid: [[10], [20], [30]],
          expected: err(ErrorType.NA),
        },
      ],
    ]);
  });

  // ---------------------------------------------------------------------------
  // RANK.AVG
  // ---------------------------------------------------------------------------
  describe("RANK.AVG", () => {
    runCases([
      [
        "unique values - same result as RANK.EQ",
        {
          formula: "=RANK.AVG(A3,A1:A5)",
          grid: [[10], [20], [30], [40], [50]],
          expected: 3,
        },
      ],
      [
        "tied values get average of their ranks",
        {
          // 10 appears at positions 1 and 3 in sorted desc order: [30,20,10,10]
          // Ranks 3 and 4 → average = 3.5
          formula: "=RANK.AVG(A1,A1:A4)",
          grid: [[10], [20], [30], [10]],
          expected: 3.5,
        },
      ],
      [
        "ascending rank with ties",
        {
          // 10 appears at positions 1 and 2 in sorted asc order: [10,10,20,30]
          // Ranks 1 and 2 → average = 1.5
          formula: "=RANK.AVG(A1,A1:A4,1)",
          grid: [[10], [20], [30], [10]],
          expected: 1.5,
        },
      ],
      [
        "number not in range returns #N/A",
        {
          formula: "=RANK.AVG(99,A1:A3)",
          grid: [[10], [20], [30]],
          expected: err(ErrorType.NA),
        },
      ],
      [
        "order argument errors are propagated",
        {
          formula: "=RANK.AVG(10,A1:A3,1/0)",
          grid: [[10], [20], [30]],
          expected: err(ErrorType.DIV0),
        },
      ],
    ]);
  });

  // ---------------------------------------------------------------------------
  // SUMPRODUCT
  // ---------------------------------------------------------------------------
  describe("SUMPRODUCT", () => {
    runCases([
      [
        "single array sums all elements",
        {
          formula: "=SUMPRODUCT(A1:A3)",
          grid: [[2], [3], [4]],
          expected: 9,
        },
      ],
      [
        "two arrays multiplies element-wise then sums",
        {
          formula: "=SUMPRODUCT(A1:A3,B1:B3)",
          grid: [
            [1, 10],
            [2, 20],
            [3, 30],
          ],
          expected: 140,
        },
      ],
      [
        "text values treated as 0",
        {
          formula: "=SUMPRODUCT(A1:A3,B1:B3)",
          grid: [
            [2, 3],
            ["text", 5],
            [4, 2],
          ],
          expected: 14,
        },
      ],
      [
        "blank values treated as 0",
        {
          formula: "=SUMPRODUCT(A1:A3,B1:B3)",
          grid: [
            [2, 3],
            [null, 5],
            [4, 2],
          ],
          expected: 14,
        },
      ],
      [
        "shape mismatch returns #VALUE!",
        {
          formula: "=SUMPRODUCT(A1:A3,B1:B2)",
          grid: [
            [1, 10],
            [2, 20],
            [3, 30],
          ],
          expected: err(ErrorType.VALUE),
        },
      ],
      [
        "three arrays",
        {
          formula: "=SUMPRODUCT(A1:A2,B1:B2,C1:C2)",
          grid: [
            [1, 2, 3],
            [4, 5, 6],
          ],
          expected: 126,
        },
      ],
    ]);
  });

  // ---------------------------------------------------------------------------
  // PERCENTOF
  // ---------------------------------------------------------------------------
  describe("PERCENTOF", () => {
    runCases([
      [
        "basic ratio - subset sum over total sum",
        {
          formula: "=PERCENTOF(A1:A2,A1:A4)",
          grid: [[10], [20], [30], [40]],
          expected: 0.3,
        },
      ],
      [
        "zero denominator returns #DIV/0!",
        {
          formula: "=PERCENTOF(A1:A2,B1:B2)",
          grid: [
            [10, 0],
            [20, 0],
          ],
          expected: err(ErrorType.DIV0),
        },
      ],
      [
        "single value case",
        {
          formula: "=PERCENTOF(A1,A1:A4)",
          grid: [[25], [25], [25], [25]],
          expected: 0.25,
        },
      ],
    ]);
  });
});
