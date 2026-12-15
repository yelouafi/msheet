import {readFileSync} from "node:fs";
import {expect, it} from "vitest";
import {isError} from "@msheet/core/errors";
import {numberBackend, isNumericValue, numericToApproxNumber} from "@msheet/core/numeric";
import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {evaluate} from "@msheet/formula/evaluator";
import {parse} from "@msheet/formula/parser";
import {createFormulaFunctionRegistry} from "@msheet/formula/function-registry";
import {FORMULA_FUNCTION_PACK as DATE_PACK} from "@msheet/formula-pack-date";
import {FORMULA_FUNCTION_PACK as LOGICAL_PACK} from "@msheet/formula-pack-logical";
import {tokenize} from "./harness";
import {FORMULA_FUNCTION_PACK} from "../index";

const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK, DATE_PACK, LOGICAL_PACK]);
const context = {
  clock: captureEvaluationClock(new Date("2026-11-15T12:00:00Z")),
  conversion: resolveValueConversion({locale: "en-US"}, numberBackend),
  currentSheet: "S", numeric: numberBackend, functionRegistry: registry,
  getCellValue: () => null, getRangeValues: () => [],
};

function value(formula: string): number | string {
  const result = evaluate(parse(tokenize(formula.replace(/^=/, "")), {functionRegistry: registry}), context);
  if (isNumericValue(result)) return numericToApproxNumber(result);
  if (isError(result)) return result.type;
  throw new Error(`${formula}: unexpected ${String(result)}`);
}

function matches(actual: number | string, excel: number | string): boolean {
  return typeof actual === "number" && typeof excel === "number"
    ? Math.abs(actual - excel) <= 1e-6 * Math.max(1, Math.abs(excel))
    : actual === excel;
}

const rows = readFileSync(new URL("./excel-accrint-oracle.tsv", import.meta.url), "utf8")
  .trim().split("\n").slice(1).map(line => line.split("\t"));
const edges = readFileSync(new URL("./excel-accrint-edges.tsv", import.meta.url), "utf8")
  .trim().split("\n").slice(1).map(line => {
    const [formula, excel] = line.split("\t");
    return {formula, excel: excel.startsWith("#") ? excel : Number(excel)};
  });

it("pins both Excel ACCRINT fixture collections after their headers", () => {
  expect(rows).toHaveLength(1560);
  for (const row of rows) expect(row).toHaveLength(14);
  expect(edges).toHaveLength(62);
});

for (const basis of [0, 1, 2, 3, 4]) {
  for (const cm of [true, false]) {
    it(`Excel ACCRINT oracle basis ${basis} calc_method ${cm}`, () => {
      expect(rows).toHaveLength(1560);
      const failures = [];
      for (const [issue, first, settle, frequency, ...results] of rows) {
        const date = (iso: string) => `DATE(${iso.split("-").map(Number).join(",")})`;
        const formula = `=ACCRINT(${date(issue)},${date(first)},${date(settle)},0.06,1000,${frequency},${basis},${cm ? "TRUE" : "FALSE"})`;
        const excel = Number(results[basis * 2 + (cm ? 0 : 1)]);
        const actual = value(formula);
        if (!matches(actual, excel)) failures.push({formula, excel, actual});
      }
      expect(failures).toEqual([]);
    });
  }
}

it("Excel ACCRINT edge validation, coercion and date limits", () => {
  expect(edges).toHaveLength(62);
  const failures = [];
  for (const {formula, excel} of edges) {
    const actual = value(formula);
    if (!matches(actual, excel)) failures.push({formula, excel, actual});
  }
  expect(failures).toEqual([]);
});

// Literal Excel values from the TSVs; each name isolates an accrual rule.
const focusedCases = [
  ["iterative clamping from first 2023-08-30", "ACCRINT(DATE(2023,2,11),DATE(2023,8,30),DATE(2024,10,3),0.06,1000,2,1,TRUE)", 98.509444048468],
  ["FALSE drops full early periods and retains the partial issue piece", "ACCRINT(DATE(2021,5,13),DATE(2023,8,30),DATE(2023,8,30),0.06,1000,2,0,FALSE)", 47.696629213483],
  ["basis-1 S uses the first period denominator", "ACCRINT(DATE(2023,2,18),DATE(2023,2,28),DATE(2023,9,16),0.06,1000,2,1,TRUE)", 34.309392265193],
  ["basis-4 old denominator uses 30E", "ACCRINT(DATE(2022,8,12),DATE(2023,2,28),DATE(2023,9,16),0.06,1000,2,4,TRUE)", 65.6336996337],
  ["basis-0 old denominator uses D360FebEnds", "ACCRINT(DATE(2023,2,11),DATE(2023,8,30),DATE(2023,8,25),0.06,1000,2,0,TRUE)", 31.968864468864],
  ["basis-2 old denominator uses D360FebEnds", "ACCRINT(DATE(2023,2,11),DATE(2023,8,30),DATE(2023,8,25),0.06,1000,2,2,TRUE)", 32.468864468864],
  ["settlement on a coupon date retains the preceding coupon", "ACCRINT(DATE(2023,1,1),DATE(2023,6,30),DATE(2023,12,31),0.06,1000,2,1,TRUE)", 60.331491712707],
  ["issue after first uses max(issue, pcd)", "ACCRINT(DATE(1900,2,1),DATE(1900,1,31),DATE(1900,3,1),0.06,1000,2,0,TRUE)", 5],
  ["negative FALSE numerator remains signed", "ACCRINT(DATE(2021,1,1),DATE(2023,6,30),DATE(2021,9,1),0.06,1000,4,4,FALSE)", -80],
  ["pre-1900 P0 is allowed when unused", "ACCRINT(DATE(2023,1,1),DATE(1900,1,31),DATE(2023,3,1),0.06,1000,2,0,TRUE)", 10.166666666667],
  ["pre-1900 P0 is rejected for basis-1 S", "ACCRINT(DATE(2023,1,1),DATE(1900,1,31),DATE(2023,3,1),0.06,1000,2,1,TRUE)", "#NUM!"],
  ["post-9999 nx is rejected even for basis 0", "ACCRINT(DATE(9999,1,1),DATE(9999,3,31),DATE(9999,11,1),0.06,1000,2,0,TRUE)", "#NUM!"],
  ["settle equal to first uses R-EARLY", "ACCRINT(DATE(2022,1,24),DATE(2023,2,28),DATE(2023,2,28),0.06,1000,1,2,TRUE)", 66.666666666667],
  ["basis-3 old partial piece uses 365/f", "ACCRINT(DATE(2023,2,11),DATE(2023,8,30),DATE(2023,8,25),0.06,1000,2,3,TRUE)", 32.054794520548],
  ["full periods include p equal to issue", "ACCRINT(DATE(2005,4,30),DATE(2005,4,30),DATE(2010,1,27),0.06,1000,4,2,TRUE)", 284.666666666667],
] as const;

it("pins the focused ACCRINT rule collection", () => expect(focusedCases).toHaveLength(15));
it.each(focusedCases)("ACCRINT %s", (_name, formula, excel) => {
  const actual = value(formula);
  expect(matches(actual, excel), `${formula}: expected ${excel}, got ${actual}`).toBe(true);
});

it("ACCRINT negative calc_method is TRUE", () => {
  expect(value("ACCRINT(DATE(2021,1,1),DATE(2023,6,30),DATE(2021,9,1),0.06,1000,4,4,-1)"))
    .toBeCloseTo(40, 10);
});

it("ACCRINT rejects first_interest input serial 0 even when P0 is unused", () => {
  expect(value("ACCRINT(DATE(2023,1,1),0,DATE(2023,3,1),0.06,1000,2,0,TRUE)"))
    .toBe("#NUM!");
});

it("ACCRINT rejects first_interest input serial -1 even when P0 is unused", () => {
  expect(value("ACCRINT(DATE(2023,1,1),-1,DATE(2023,3,1),0.06,1000,2,0,TRUE)"))
    .toBe("#NUM!");
});

it("ACCRINT rejects issue input serial 0", () => {
  expect(value("ACCRINT(0,DATE(2023,6,30),DATE(2023,3,1),0.06,1000,2,0,TRUE)"))
    .toBe("#NUM!");
});

it("ACCRINT accepts first_interest input serial 1 when P0 is unused", () => {
  expect(value("ACCRINT(DATE(2023,1,1),1,DATE(2023,3,1),0.06,1000,2,0,TRUE)"))
    .toBe(10);
});

it("ACCRINT range guards reject huge dates quickly", () => {
  expect(value("ACCRINT(DATE(2023,1,1),DATE(2023,6,30),1E8,0.06,1000,4,0)")).toBe("#NUM!");
  expect(value("ACCRINT(1,1E10,2E10,0.06,1000,2,0)")).toBe("#NUM!");
  expect(value("ACCRINT(2958464,2958466,2958465,0.06,1000,2,0)")).toBe("#NUM!");
  expect(value("ACCRINT(2958466,2958465,2958467,0.06,1000,2,0,FALSE)")).toBe("#NUM!");
  expect(value("ACCRINT(DATE(2023,1,1),DATE(2023,6,30),1E8,0.06,1000,4,0,FALSE)")).toBe("#NUM!");
}, 1000);

it("ACCRINT serial 60 is not a real February month end", () => {
  // Excel-confirmed (39.895604395604): serial 60 is not a real month end, so
  // non-EOM rolls give Aug 28 / Feb 28 / Aug 28; A = 3/180 + 1 + 57/182.
  expect(value("ACCRINT(DATE(1901,1,1),60,DATE(1901,9,1),0.06,1000,2,0,TRUE)"))
    .toBeCloseTo(39.8956043956044, 10);
  // Serial 59 is the real February end; its schedule retains month ends.
  expect(value("ACCRINT(DATE(1901,1,1),59,DATE(1901,9,1),0.06,1000,2,0,TRUE)"))
    .toBeCloseTo(39.6666666666667, 10);
});

it("ACCRINT walks more than 10000 periods within the supported date range", () => {
  // Basis 0, day-one coupons: 8,099 years at 60 interest per year.
  expect(value("ACCRINT(DATE(1900,1,1),DATE(1900,4,1),DATE(9999,1,1),0.06,1000,4,0,TRUE)"))
    .toBe(485940);
  // Basis 1 uses 91 days before the first coupon (including serial 60),
  // then 32,395 full periods and a 92/91 settlement piece.
  expect(value("ACCRINT(DATE(1900,1,1),DATE(1900,4,1),DATE(9999,1,1),0.06,1000,4,1,TRUE)"))
    .toBeCloseTo(485940.16483516485, 8);
});
