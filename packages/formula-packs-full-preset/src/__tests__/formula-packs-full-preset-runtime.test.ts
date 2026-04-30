import { describe, it } from "vitest";
import {
  createFormulaPackAuditRunner,
  ErrorType,
  err,
  matrix,
  type AuditFormulaCase,
} from "@msheet/formula/test-utils/conformity";
import { FORMULA_FUNCTION_PACK } from "../index";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

const runPresetCase = createFormulaPackAuditRunner([FORMULA_FUNCTION_PACK]);

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runPresetCase(spec));
  });
}

describe("formula packs full preset runtime composition", () => {
  describe("array predicates with text and information functions", () => {
    const cells = {
      "0,0": "apple pie",
      "1,0": "berry tart",
      "2,0": "apricot jam",
      "3,0": null,
      "4,0": "melon bowl",
      "0,1": 101,
      "0,2": "apple",
      "1,1": 202,
      "1,2": "berry",
      "2,1": 303,
      "2,2": "apricot",
      "3,1": 404,
      "3,2": "empty",
      "4,1": 505,
      "4,2": "melon",
      "0,4": "ap",
    };

    runCases([
      ["lifts SEARCH over range inputs", {
        formula: "=SEARCH(E1,A1:A5)",
        cells,
        expected: matrix([
          [1],
          [err(ErrorType.VALUE)],
          [1],
          [err(ErrorType.VALUE)],
          [err(ErrorType.VALUE)],
        ]),
      }],
      ["lifts ISNUMBER around SEARCH error results", {
        formula: "=ISNUMBER(SEARCH(E1,A1:A5))",
        cells,
        expected: matrix([[true], [false], [true], [false], [false]]),
      }],
      ["lets FILTER consume text and information predicates", {
        formula: '=FILTER(B1:C5,ISNUMBER(SEARCH(E1,A1:A5)),"No Match")',
        cells,
        expected: matrix([
          [101, "apple"],
          [303, "apricot"],
        ]),
      }],
    ]);
  });

  runCases([
    ["lets array lambdas call math functions", {
      formula: "=BYCOL(A1:C2,LAMBDA(col,SUMSQ(col)))",
      cells: {
        "0,0": 1,
        "0,1": 2,
        "0,2": 3,
        "1,0": 4,
        "1,1": 5,
        "1,2": 6,
      },
      expected: matrix([[17, 29, 45]]),
    }],
    ["lets lookup consume computed array return arrays", {
      formula: '=XLOOKUP("bananas", A1:A3, CHOOSECOLS(B1:D3,3,1))',
      cells: {
        "0,0": "apples",
        "1,0": "bananas",
        "2,0": "carrots",
        "0,1": 10,
        "0,2": 100,
        "1,1": 20,
        "1,2": 200,
        "2,1": 30,
        "2,2": 300,
        "0,3": 1000,
        "1,3": 2000,
        "2,3": 3000,
      },
      expected: matrix([[2000, 20]]),
    }],
  ]);
});
