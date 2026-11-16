import {expectOddCouponExcel} from "./odd-coupon-test-utils";
import {readFileSync} from "node:fs";
import {expect, it} from "vitest";
import {numberBackend, isNumericValue, numericToApproxNumber} from "@msheet/core/numeric";
import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {evaluate} from "@msheet/formula/evaluator";
import {parse} from "@msheet/formula/parser";
import {createFormulaFunctionRegistry} from "@msheet/formula/function-registry";
import {tokenize} from "./harness";
import {FORMULA_FUNCTION_PACK} from "../index";
import {COUPDAYS_KNOWN_DIVERGENCES, COUPDAYSNC_KNOWN_DIVERGENCES} from "./coupon-eom-known-gaps";
import {FORMULA_FUNCTION_PACK as DATE_PACK} from "@msheet/formula-pack-date";

const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK, DATE_PACK]);
const context = {
  clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")),
  conversion: resolveValueConversion({locale: "en-US"}, numberBackend),
  currentSheet: "S", numeric: numberBackend, functionRegistry: registry,
  getCellValue: () => null, getRangeValues: () => [],
};

function value(formula: string): number {
  const result = evaluate(parse(tokenize(formula.replace(/^=/, "")), {functionRegistry: registry}), context);
  if (!isNumericValue(result)) throw new Error(`${formula}: expected numeric result, got ${String(result)}`);
  return numericToApproxNumber(result);
}

const rows = readFileSync(new URL("./excel-coupon-oracle.tsv", import.meta.url), "utf8")
  .trim().split("\n").map(line => {
    const [formula, excel] = line.split("\t");
    return {formula, excel: Number(excel), family: formula.slice(1, formula.indexOf("("))};
  });

const familyCounts = {COUPDAYSNC: 1766, COUPDAYBS: 903, PRICE: 894, COUPDAYS: 890, COUPPCD: 875, COUPNCD: 875, COUPNUM: 13, YIELD: 13, DURATION: 13, YEARFRAC: 8, ACCRINT: 6, ODDFPRICE: 3, ODDLPRICE: 2, DAYS360: 2, ODDFYIELD: 1, ODDLYIELD: 1, MDURATION: 1, ACCRINTM: 1, DISC: 1};
const knownGaps = new Map([...COUPDAYS_KNOWN_DIVERGENCES, ...COUPDAYSNC_KNOWN_DIVERGENCES]
  .map(([formula, excel, msheet]) => [formula, {excel, msheet}]));

it("pins the Excel COUP-EOM oracle collection", () => {
  expect(rows).toHaveLength(6268);
  const counts: Record<string, number> = {};
  for (const row of rows) counts[row.family] = (counts[row.family] ?? 0) + 1;
  expect(counts).toEqual(familyCounts);
});

for (const family of Object.keys(familyCounts) as (keyof typeof familyCounts)[]) {
  it(`Excel COUP-EOM ${family} oracle results`, () => {
    const selected = rows.filter(row => row.family === family);
    expect(selected).toHaveLength(familyCounts[family]);
    const failures = [];
    for (const {formula, excel} of selected) {
      if (/^=ODD[FL](PRICE|YIELD)\(/.test(formula)) {
        expectOddCouponExcel(formula, excel);
        continue;
      }
      const actual = value(formula);
      const gap = knownGaps.get(formula);
      if (gap) {
        expect(excel, formula).toBe(gap.excel);
        if (actual !== gap.msheet) failures.push({formula, excel, msheet: gap.msheet, actual});
        continue;
      }
      const tolerance = ["PRICE", "YIELD", "DURATION", "MDURATION", "ACCRINT", "ACCRINTM", "DISC", "YEARFRAC"].includes(family) ? 1e-6 : 0;
      if (!(Math.abs(actual - excel) <= tolerance)) failures.push({formula, excel, actual});
    }
    expect(failures).toEqual([]);
  });
}

it("pins remaining coupon day-count divergences and oracle coverage", () => {
  expect(COUPDAYS_KNOWN_DIVERGENCES).toHaveLength(111);
  expect(COUPDAYSNC_KNOWN_DIVERGENCES).toHaveLength(1);
  expect(knownGaps.size).toBe(112);
  for (const [formula, {excel}] of knownGaps) {
    expect(rows.filter(row => row.formula === formula && row.excel === excel), formula).toHaveLength(1);
  }
  const grid = rows.slice(0, 6034);
  expect(grid).toHaveLength(6034);
  expect(grid.filter(row => row.family === "PRICE")).toHaveLength(862);
  const periods = grid.filter(row => row.family === "COUPDAYS");
  expect(periods).toHaveLength(862);
  // Categorization only: expected day counts remain literal Excel/msheet values.
  const eom = periods.filter(({formula}) => {
    const dates = [...formula.matchAll(/DATE\((\d+),(\d+),(\d+)\)/g)];
    const [, year, month, day] = dates[1];
    return Number(day) === new Date(Date.UTC(Number(year), Number(month), 0)).getUTCDate();
  });
  expect(eom).toHaveLength(642);
  expect(eom.filter(row => !knownGaps.has(row.formula))).toHaveLength(535);
  expect(periods.filter(row => !eom.includes(row))).toHaveLength(220);
  expect(grid.filter(row => row.family === "COUPDAYS" && knownGaps.has(row.formula))).toHaveLength(107);
  expect(rows.slice(6034).filter(row => row.family === "COUPDAYS" && knownGaps.has(row.formula))).toHaveLength(4);
  expect(rows.slice(6034).filter(row => ["PRICE", "YIELD", "DURATION", "MDURATION"].includes(row.family))).toHaveLength(59);
});

it("uses real month ends at serial 60 and extends previous coupons before 1900", () => {
  // 1900-02-29 is fictitious, so it is not an EOM anchor. Excel PCD is 0;
  // msheet's continuous pre-1900 extension derives 1899-11-29, serial -32.
  expect(value("COUPPCD(30,60,4,1)")).toBe(-32);
  expect(value("COUPNCD(20,60,4,1)")).toBe(60);
  expect(value("COUPPCD(70,425,2,0)")).toBe(59);
});

it("uses Gregorian February 1900 month ends for COUPDAYS basis 1", () => {
  // Derived continuous-calendar pins: real EOM maturity 59 rolls to Nov 30
  // (serial -31), then clamps forward to 59: 90 days. Fictitious maturity 60
  // keeps Nov 29 (serial -32), then overflows forward to 60: 92 days.
  const cases = [
    ["COUPDAYS(30,59,4,1)", 90],
    ["COUPDAYS(30,60,4,1)", 92],
  ] as const;
  expect(cases).toHaveLength(2);
  for (const [formula, days] of cases) {
    expect.soft(value(formula), formula).toBe(days);
  }
});

it("Excel rejects clamped first coupons off maturity's month-end schedule", () => {
  const cases = [
    ["ODDFPRICE(DATE(2023,12,1),DATE(2024,6,30),DATE(2023,11,1),DATE(2023,12,30),0.05,0.06,100,2,1)", "#NUM!"],
    ["ODDFYIELD(DATE(2023,12,1),DATE(2024,6,30),DATE(2023,11,1),DATE(2023,12,30),0.05,98,100,2,1)", "#NUM!"],
  ] as const;
  expect(cases).toHaveLength(2);
  for (const [formula, excel] of cases) expectOddCouponExcel(formula, excel);
});

it("applies shared rule 2 to ACCRINT, AMORLINC and AMORDEGRC", () => {
  const cases = [
    ["ACCRINT(DATE(2023,2,28),DATE(2023,8,31),DATE(2023,5,31),0.1,1000,2,0)", 25.2777778, 1e-6],
    ["AMORLINC(1000,DATE(2023,2,28),DATE(2023,5,31),100,0,0.1,0)", 25.2777778, 1e-6],
    ["AMORDEGRC(1000,DATE(2023,2,28),DATE(2023,5,31),100,0,0.1,0)", 63, 0],
  ] as const;
  expect(cases).toHaveLength(3);
  for (const [formula, excel, tolerance] of cases) {
    expect.soft(Math.abs(value(formula) - excel), formula).toBeLessThanOrEqual(tolerance);
  }
});

it("Excel additional ODDF and ODDL month-end probes", () => {
  const cases = [
    ["ODDFPRICE(DATE(2023,12,1),DATE(2024,6,30),DATE(2023,11,1),DATE(2023,12,31),0.05,0.06,100,2,1)", 99.439808751781],
    ["ODDLPRICE(DATE(2023,3,31),DATE(2023,5,31),DATE(2023,2,28),0.05,0.06,100,4,0)", 99.846595064804],
    ["ODDFPRICE(DATE(2023,3,31),DATE(2024,8,31),DATE(2023,2,28),DATE(2023,8,31),0.05,0.06,100,2,0)", 98.671840021251],
  ] as const;
  expect(cases).toHaveLength(3);
  for (const [formula, excel] of cases) expectOddCouponExcel(formula, excel);
});

it("Excel ODD period rolls and long quasi-coupons", () => {
  const cases = [
    ["ODDFPRICE(DATE(2023,12,1),DATE(2025,2,28),DATE(2023,5,1),DATE(2024,2,29),0.05,0.06,100,2,1)", 95.806742609786],
    ["ODDFYIELD(DATE(2023,12,1),DATE(2025,2,28),DATE(2023,5,1),DATE(2024,2,29),0.05,98,100,2,1)", 0.046696505772],
    ["ODDLPRICE(DATE(2024,5,15),DATE(2024,6,30),DATE(2024,4,30),0.05,0.06,100,2,1)", 99.873723902347],
    ["ODDLYIELD(DATE(2024,5,15),DATE(2024,6,30),DATE(2024,4,30),0.05,98,100,2,1)", 0.212953117799],
    ["ODDLPRICE(DATE(2024,2,1),DATE(2024,6,30),DATE(2023,5,30),0.05,0.06,100,2,1)", 99.517712556802],
    ["ODDLYIELD(DATE(2024,2,1),DATE(2024,6,30),DATE(2023,5,30),0.05,98,100,2,1)", 0.097313894011],
  ] as const;
  expect(cases).toHaveLength(6);
  for (const [formula, excel] of cases) expectOddCouponExcel(formula, excel);
});
