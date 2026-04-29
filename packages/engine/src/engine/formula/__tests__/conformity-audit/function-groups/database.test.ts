import { describe, it } from "vitest";
import { approx, ErrorType, err, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

const ORCHARD_DATABASE = {
  "0,0": "Tree",
  "0,1": "Height",
  "0,2": "Age",
  "0,3": "Yield",
  "0,4": "Profit",
  "1,0": "Apple",
  "1,1": 18,
  "1,2": 20,
  "1,3": 14,
  "1,4": 105,
  "2,0": "Pear",
  "2,1": 12,
  "2,2": 12,
  "2,3": 10,
  "2,4": 96,
  "3,0": "Cherry",
  "3,1": 13,
  "3,2": 14,
  "3,3": 9,
  "3,4": 105,
  "4,0": "Apple",
  "4,1": 14,
  "4,2": 15,
  "4,3": 10,
  "4,4": 75,
  "5,0": "Pear",
  "5,1": 9,
  "5,2": 8,
  "5,3": 8,
  "5,4": 76.8,
  "6,0": "Apple",
  "6,1": 8,
  "6,2": 9,
  "6,3": 6,
  "6,4": 45,
  "7,0": "Apple",
  "7,1": 16,
  "7,2": 20,
  "7,3": 12,
  "7,4": 80,
} as const;

function withCriteria(
  criteria: Record<string, string | number | boolean | null>,
) {
  return {
    ...ORCHARD_DATABASE,
    ...criteria,
  };
}

describe("conformity audit: database functions (planned / TDD north star)", () => {
  runCases([
    [
      "DAVERAGE averages the matching numeric field values",
      {
        formula: '=DAVERAGE(A1:E8,"Yield",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Apple",
        }),
        expected: 10.5,
      },
    ],
    [
      "DCOUNT counts numeric values in the requested field",
      {
        formula: '=DCOUNT(A1:E8,"Age",G1:H2)',
        cells: withCriteria({
          "0,6": "Tree",
          "0,7": "Height",
          "1,6": "Apple",
          "1,7": ">10",
        }),
        expected: 3,
      },
    ],
    [
      "DCOUNTA counts non-empty values in the requested field",
      {
        formula: '=DCOUNTA(A1:E8,"Tree",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Apple",
        }),
        expected: 4,
      },
    ],
    [
      "DCOUNT accepts an omitted field argument and counts matching records",
      {
        formula: "=DCOUNT(A1:E8,,G1:G2)",
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Apple",
        }),
        expected: 4,
      },
    ],
    [
      "DCOUNTA accepts an omitted field argument and counts matching records",
      {
        formula: "=DCOUNTA(A1:E8,,G1:G2)",
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Apple",
        }),
        expected: 4,
      },
    ],
    [
      "DGET returns the field value when exactly one row matches",
      {
        formula: '=DGET(A1:E8,"Profit",G1:H2)',
        cells: withCriteria({
          "0,6": "Tree",
          "0,7": "Height",
          "1,6": "Pear",
          "1,7": 12,
        }),
        expected: 96,
      },
    ],
    [
      "DGET returns #NUM! when multiple rows match",
      {
        formula: '=DGET(A1:E8,"Profit",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Apple",
        }),
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "DGET returns #VALUE! when no rows match",
      {
        formula: '=DGET(A1:E8,"Profit",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Plum",
        }),
        expected: err(ErrorType.VALUE),
      },
    ],
    [
      "DMAX returns the maximum matching numeric value",
      {
        formula: '=DMAX(A1:E8,"Profit",G1:H2)',
        cells: withCriteria({
          "0,6": "Tree",
          "0,7": "Height",
          "1,6": "A*",
          "1,7": ">=14",
        }),
        expected: 105,
      },
    ],
    [
      "DMIN returns the minimum matching numeric value",
      {
        formula: '=DMIN(A1:E8,"Profit",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Apple",
        }),
        expected: 45,
      },
    ],
    [
      "DPRODUCT returns the product of the matching numeric values",
      {
        formula: '=DPRODUCT(A1:E8,"Yield",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Pear",
        }),
        expected: 80,
      },
    ],
    [
      "DSTDEV returns the sample standard deviation of the matching values",
      {
        formula: '=DSTDEV(A1:E8,"Yield",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Apple",
        }),
        expected: approx(3.41565, 5),
      },
    ],
    [
      "DSTDEVP returns the population standard deviation of the matching values",
      {
        formula: '=DSTDEVP(A1:E8,"Yield",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Apple",
        }),
        expected: approx(2.95804, 5),
      },
    ],
    [
      "DSUM returns the sum of the matching numeric values",
      {
        formula: '=DSUM(A1:E8,"Profit",G1:G2)',
        cells: withCriteria({
          "0,6": "Height",
          "1,6": ">=14",
        }),
        expected: 260,
      },
    ],
    [
      "DVAR returns the sample variance of the matching values",
      {
        formula: '=DVAR(A1:E8,"Yield",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Apple",
        }),
        expected: approx(11.66667, 5),
      },
    ],
    [
      "DVARP returns the population variance of the matching values",
      {
        formula: '=DVARP(A1:E8,"Yield",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Apple",
        }),
        expected: 8.75,
      },
    ],
    [
      "DSUM supports OR across multiple criteria rows",
      {
        formula: '=DSUM(A1:E8,"Yield",G1:G3)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Pear",
          "2,6": "Cherry",
        }),
        // Pear yields 10 + 8 = 18, Cherry yield 9 => 27
        expected: 27,
      },
    ],
    [
      "DCOUNT treats a blank criteria cell as match-all for that column",
      {
        formula: '=DCOUNT(A1:E8,"Yield",G1:H2)',
        cells: withCriteria({
          "0,6": "Tree",
          "0,7": "Height",
          "1,6": "Apple",
          // H2 intentionally blank => match-all on Height
        }),
        // Apple rows (all four) have numeric yields => 4
        expected: 4,
      },
    ],
    [
      "DSUM matches blank cells when the criteria is = under the target header",
      {
        formula: '=DSUM(A1:E8,"Yield",G1:G2)',
        cells: withCriteria({
          "4,4": null,
          "0,6": "Profit",
          "1,6": "=",
        }),
        expected: 10,
      },
    ],
    [
      "DSUM resolves the field argument by positional (1-based) index",
      {
        formula: "=DSUM(A1:E8,4,G1:G2)",
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Apple",
        }),
        // Yield column is index 4 => 14+10+6+12 = 42
        expected: 42,
      },
    ],
    [
      "DSUM returns #VALUE! when the field name does not match any header",
      {
        formula: '=DSUM(A1:E8,"Nope",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Apple",
        }),
        expected: err(ErrorType.VALUE),
      },
    ],
    [
      "DSUM returns #VALUE! when the positional field index is out of range",
      {
        formula: "=DSUM(A1:E8,99,G1:G2)",
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Apple",
        }),
        expected: err(ErrorType.VALUE),
      },
    ],
    [
      "DSUM returns 0 when no rows match the criteria",
      {
        formula: '=DSUM(A1:E8,"Yield",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Plum",
        }),
        expected: 0,
      },
    ],
    [
      "DMAX returns 0 when no rows match the criteria",
      {
        formula: '=DMAX(A1:E8,"Yield",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Plum",
        }),
        expected: 0,
      },
    ],
    [
      "DMIN returns 0 when no rows match the criteria",
      {
        formula: '=DMIN(A1:E8,"Yield",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Plum",
        }),
        expected: 0,
      },
    ],
    [
      "DPRODUCT returns 0 when no rows match the criteria",
      {
        formula: '=DPRODUCT(A1:E8,"Yield",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Plum",
        }),
        expected: 0,
      },
    ],
    [
      "DAVERAGE returns #DIV/0! when no rows match the criteria",
      {
        formula: '=DAVERAGE(A1:E8,"Yield",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Plum",
        }),
        expected: err(ErrorType.DIV0),
      },
    ],
    [
      "DSTDEV returns #DIV/0! when fewer than two numeric matches",
      {
        formula: '=DSTDEV(A1:E8,"Yield",G1:H2)',
        cells: withCriteria({
          "0,6": "Tree",
          "0,7": "Height",
          "1,6": "Pear",
          "1,7": 12,
        }),
        expected: err(ErrorType.DIV0),
      },
    ],
    [
      "DVAR returns #DIV/0! when fewer than two numeric matches",
      {
        formula: '=DVAR(A1:E8,"Yield",G1:H2)',
        cells: withCriteria({
          "0,6": "Tree",
          "0,7": "Height",
          "1,6": "Pear",
          "1,7": 12,
        }),
        expected: err(ErrorType.DIV0),
      },
    ],
    [
      "DSTDEVP returns #DIV/0! when no numeric matches",
      {
        formula: '=DSTDEVP(A1:E8,"Yield",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Plum",
        }),
        expected: err(ErrorType.DIV0),
      },
    ],
    [
      "DVARP returns #DIV/0! when no numeric matches",
      {
        formula: '=DVARP(A1:E8,"Yield",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Plum",
        }),
        expected: err(ErrorType.DIV0),
      },
    ],
    [
      "DCOUNT returns 0 when no rows match",
      {
        formula: '=DCOUNT(A1:E8,"Yield",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Plum",
        }),
        expected: 0,
      },
    ],
    [
      "DCOUNTA returns 0 when no rows match",
      {
        formula: '=DCOUNTA(A1:E8,"Tree",G1:G2)',
        cells: withCriteria({
          "0,6": "Tree",
          "1,6": "Plum",
        }),
        expected: 0,
      },
    ],
  ]);
});
