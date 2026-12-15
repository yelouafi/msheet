import {readFileSync} from "node:fs";
import {expect, it} from "vitest";
import {value, matches, expectOddCouponExcel} from "./odd-coupon-test-utils";

const readRows = (name: string) => readFileSync(new URL(name, import.meta.url), "utf8")
  .trim().split("\n").slice(1).map(line => line.split("\t"));
const first = readRows("./excel-oddf-oracle.tsv");
const last = readRows("./excel-oddl-oracle.tsv");
const edges = readRows("./excel-odd-edges.tsv");
const expected = (cell: string) => cell.startsWith("#") ? cell : Number(cell);
const date = (iso: string) => `DATE(${iso.split("-").map(Number).join(",")})`;

it("pins all Excel odd-coupon fixture collections and columns", () => {
  expect(first).toHaveLength(1144);
  expect(last).toHaveLength(588);
  expect(edges).toHaveLength(999);
  for (const row of first) expect(row).toHaveLength(15);
  for (const row of last) expect(row).toHaveLength(14);
  for (const row of edges) expect(row).toHaveLength(2);
});

for (const basis of [0, 1, 2, 3, 4]) {
  for (const yieldFunction of [false, true]) {
    it(`Excel ODDF oracle basis ${basis} ${yieldFunction ? "yield" : "price"}`, () => {
      expect(first).toHaveLength(1144);
      const failures = [];
      for (const [s, m, i, f, frequency, ...results] of first) {
        const formula = `ODDF${yieldFunction ? "YIELD" : "PRICE"}(${date(s)},${date(m)},${date(i)},${date(f)},0.05,${yieldFunction ? 98 : 0.06},100,${frequency},${basis})`;
        const excel = expected(results[basis * 2 + Number(yieldFunction)]);
        const actual = value(formula);
        if (!matches(actual, excel)) failures.push({formula, excel, actual});
      }
      expect(failures).toEqual([]);
    });
    it(`Excel ODDL oracle basis ${basis} ${yieldFunction ? "yield" : "price"}`, () => {
      expect(last).toHaveLength(588);
      const failures = [];
      for (const [s, m, l, frequency, ...results] of last) {
        const formula = `ODDL${yieldFunction ? "YIELD" : "PRICE"}(${date(s)},${date(m)},${date(l)},0.05,${yieldFunction ? 98 : 0.06},100,${frequency},${basis})`;
        const excel = expected(results[basis * 2 + Number(yieldFunction)]);
        const actual = value(formula);
        if (!matches(actual, excel)) failures.push({formula, excel, actual});
      }
      expect(failures).toEqual([]);
    });
  }
}

it("Excel ODD edge validation, range, existing pins and varied parameters", () => {
  expect(edges).toHaveLength(999);
  const failures = [];
  for (const [formula, cell] of edges) {
    const excel = expected(cell);
    const actual = value(formula);
    if (!matches(actual, excel)) failures.push({formula, excel, actual});
  }
  expect(failures).toEqual([]);
});

// Literal Excel values from the supplied fixtures, isolating individual rules.
const focusedCases = [
  ["basis 1 E anchors at February-end first coupon rather than non-EOM maturity", "ODDFPRICE(DATE(2023,2,9),DATE(2025,8,30),DATE(2023,2,8),DATE(2023,2,28),0.05,0.06,100,2,1)", 97.669010728635],
  ["direct maturity schedule accepts August 30", "ODDFPRICE(DATE(2024,8,11),DATE(2025,8,30),DATE(2024,8,10),DATE(2024,8,30),0.05,0.06,100,2,0)", 98.997745815657],
  ["direct maturity schedule rejects August 28 after an intervening February clamp", "ODDFPRICE(DATE(2003,5,7),DATE(2013,8,30),DATE(2002,5,17),DATE(2005,8,28),0.05,0.06,100,1,0)", "#NUM!"],
  ["month-end maturity rejects a clamped non-month-end first coupon", "ODDFPRICE(DATE(2024,8,11),DATE(2025,2,28),DATE(2024,8,10),DATE(2024,8,30),0.05,0.06,100,4,0)", "#NUM!"],
  ["exact integer DFC equals E rejects basis 0 (basis 3 frequency 2 or 4 cannot equal integer DFC)", "ODDFPRICE(DATE(2024,3,1),DATE(2026,7,15),DATE(2024,1,15),DATE(2024,7,15),0.05,0.06,100,2,0)", "#NUM!"],
  ["exact integer DFC equals E rejects basis 1", "ODDFPRICE(DATE(2024,3,1),DATE(2026,7,15),DATE(2024,1,15),DATE(2024,7,15),0.05,0.06,100,2,1)", "#NUM!"],
  ["same dates allow basis 2 when DFC differs from E", "ODDFPRICE(DATE(2024,3,1),DATE(2026,7,15),DATE(2024,1,15),DATE(2024,7,15),0.05,0.06,100,2,2)", 97.806981759994],
  ["basis 3 half-year E is fractional and cannot equal integer DFC", "ODDFPRICE(DATE(2024,3,1),DATE(2026,7,15),DATE(2024,1,15),DATE(2024,7,15),0.05,0.06,100,2,3)", 97.811983703592],
  ["short first coupon discounts the fractional coupon", "ODDFPRICE(DATE(2024,3,1),DATE(2026,7,15),DATE(2024,1,16),DATE(2024,7,15),0.05,0.06,100,2,0)", 97.812448837493],
  ["long first month-end quasi count adds a settlement period", "ODDFPRICE(DATE(2023,12,1),DATE(2025,2,28),DATE(2023,5,1),DATE(2024,2,29),0.05,0.06,100,2,1)", 95.806742609786],
  ["long first mid-month quasi count has no extra month-end period", "ODDFPRICE(DATE(2024,3,1),DATE(2026,7,15),DATE(2023,7,15),DATE(2024,7,15),0.05,0.06,100,2,0)", 97.757735190325],
  ["long first basis 2 DSC counts forward to ncd", "ODDFPRICE(DATE(1982,4,25),DATE(1986,2,15),DATE(1981,6,13),DATE(1982,8,15),0.05,0.06,100,2,2)", 96.498269829072],
  ["long first basis 3 DSC counts forward to ncd", "ODDFPRICE(DATE(1982,4,25),DATE(1986,2,15),DATE(1981,6,13),DATE(1982,8,15),0.05,0.06,100,2,3)", 96.572042203599],
  ["long first basis 1 divides each iterative quasi piece by its own nl", "ODDFPRICE(DATE(1982,4,25),DATE(1986,2,15),DATE(1981,6,13),DATE(1982,8,15),0.05,0.06,100,2,1)", 96.569459735245],
  ["long last coupon uses simple interest across summed quasi fractions", "ODDLPRICE(400,500,200,0.05,0.06,100,2,1)", 99.68389682921],
  ["last coupon D360BothEnds promotes maturity on the 31st", "ODDLPRICE(DATE(2023,3,31),DATE(2023,5,31),DATE(2023,2,28),0.05,0.06,100,4,0)", 99.846595064804],
  ["first yield solver permits negative yield", "ODDFYIELD(DATE(2024,3,1),DATE(2026,7,15),DATE(2024,1,20),DATE(2024,7,15),0.05,200,100,2,0)", -0.238475511753],
  ["first yield solver permits very large yield", "ODDFYIELD(DATE(2024,3,1),DATE(2026,7,15),DATE(2024,1,20),DATE(2024,7,15),0.05,0.01,100,2,0)", 14.558873817435],
  ["last yield permits values below negative frequency", "ODDLYIELD(DATE(2024,8,1),DATE(2024,12,15),DATE(2024,6,30),0.05,1000,100,2,0)", -2.411872002871],
  ["pre-1900 pcd rejects even basis 0", "ODDFPRICE(DATE(1900,3,10),DATE(1901,9,30),DATE(1900,3,5),DATE(1900,3,31),0.05,0.06,100,2,0)", "#NUM!"],
  ["iterative last-coupon step past 9999 rejects even basis 0", "ODDLPRICE(DATE(9999,10,1),DATE(9999,12,31),DATE(9999,6,30),0.05,0.06,100,1,0)", "#NUM!"],
  ["QuasiCount useEom handles August 30 and month-end settlement", "ODDFPRICE(DATE(2025,2,28),DATE(2026,8,30),DATE(2024,12,1),DATE(2025,8,30),0.05,0.06,105,4,0)", 103.094763876382],
  ["date argument beyond Excel maximum rejects", "ODDLPRICE(45000,2958466,44900,0.05,0.06,100,2,0)", "#NUM!"],
] as const;

it("pins the focused Excel ODD rule collection", () => expect(focusedCases).toHaveLength(23));
it.each(focusedCases)("Excel ODD rule: %s", (_name, formula, excel) => expectOddCouponExcel(formula, excel));

const yieldSearchCases = [
  ["zero-rate long maturity at par", "ODDFYIELD(DATE(2024,3,1),DATE(2050,7,15),DATE(2024,1,20),DATE(2024,7,15),0,100,100,2,0)", 0],
  ["zero-rate long maturity below par", "ODDFYIELD(DATE(2024,3,1),DATE(2050,7,15),DATE(2024,1,20),DATE(2024,7,15),0,80,100,2,0)", 0.00847923385],
  ["positive-rate long maturity at par", "ODDFYIELD(DATE(2024,3,1),DATE(2050,7,15),DATE(2024,1,20),DATE(2024,7,15),0.05,100,100,2,0)", 0.049996844621],
  ["huge yields up to 1e10 at price 1E-30", "ODDFYIELD(DATE(2024,3,1),DATE(2026,7,15),DATE(2024,1,20),DATE(2024,7,15),0,1E-30,100,2,0)", 11111190.57841],
  ["huge yields up to 1e10 at price 1E-10", "ODDFYIELD(DATE(2024,3,1),DATE(2026,7,15),DATE(2024,1,20),DATE(2024,7,15),0,1E-10,100,2,0)", 674.556390134676],
  ["huge yields up to 1e10 at price 1E-3", "ODDFYIELD(DATE(2024,3,1),DATE(2026,7,15),DATE(2024,1,20),DATE(2024,7,15),0,1E-3,100,2,0)", 20.640924906495],
  ["huge yields up to 1e10 with a long first coupon", "ODDFYIELD(DATE(2024,3,1),DATE(2026,7,15),DATE(2023,1,20),DATE(2024,7,15),0.05,1E-3,100,2,1)", 3.143859820592],
  ["#NUM! below the frequency-scaled lower bound at price 1E+6", "ODDFYIELD(DATE(2024,3,1),DATE(2026,7,15),DATE(2024,1,20),DATE(2024,7,15),0,1E+6,100,2,0)", "#NUM!"],
  ["#NUM! below the frequency-scaled lower bound at price 1E+30", "ODDFYIELD(DATE(2024,3,1),DATE(2026,7,15),DATE(2024,1,20),DATE(2024,7,15),0,1E+30,100,2,0)", "#NUM!"],
  ["zero-rate long maturity with annual coupons", "ODDFYIELD(DATE(2024,3,1),DATE(2050,7,15),DATE(2024,1,20),DATE(2024,7,15),0,100,100,1,0)", 0],
] as const;

it("pins the ODDFYIELD search probe collection", () => expect(yieldSearchCases).toHaveLength(10));
it.each(yieldSearchCases)("Excel ODDFYIELD search: %s", (_name, formula, excel) => expectOddCouponExcel(formula, excel));

const passTwoCases = [
  ["quarterly lower bound permits yield below -1 at price 300", "ODDFYIELD(DATE(2024,3,1),DATE(2024,10,15),DATE(2024,1,20),DATE(2024,4,15),0.05,300,100,4,0)", -1.403204277136],
  ["quarterly lower bound permits yield below -2 at price 1000", "ODDFYIELD(DATE(2024,3,1),DATE(2024,10,15),DATE(2024,1,20),DATE(2024,4,15),0.05,1000,100,4,0)", -2.4021951646],
  ["quarterly lower bound rejects price 1E+4", "ODDFYIELD(DATE(2024,3,1),DATE(2024,10,15),DATE(2024,1,20),DATE(2024,4,15),0.05,1E+4,100,4,0)", "#NUM!"],
  ["quarterly lower bound rejects price 1E+6", "ODDFYIELD(DATE(2024,3,1),DATE(2024,10,15),DATE(2024,1,20),DATE(2024,4,15),0.05,1E+6,100,4,0)", "#NUM!"],
  ["annual lower bound permits price 500", "ODDFYIELD(DATE(2024,3,1),DATE(2025,4,15),DATE(2024,1,20),DATE(2024,4,15),0.05,500,100,1,0)", -0.750724488527],
  ["zero last discount span returns zero yield for basis 0", "ODDLYIELD(DATE(2025,5,29),DATE(2025,5,31),DATE(2024,8,31),0.05,98,100,4,0)", 0],
  ["zero last discount span returns redemption price", "ODDLPRICE(DATE(2025,5,29),DATE(2025,5,31),DATE(2024,8,31),0.05,0.06,100,4,0)", 100],
  ["zero last discount span returns zero yield for basis 1", "ODDLYIELD(DATE(2025,5,30),DATE(2025,5,31),DATE(2024,8,31),0.05,98,100,4,1)", 0],
] as const;

it("pins all eight Excel fix pass 2 literals", () => expect(passTwoCases).toHaveLength(8));
it.each(passTwoCases)("Excel ODD fix pass 2: %s", (_name, formula, excel) => expectOddCouponExcel(formula, excel));

// Excel caps its solver at this value for both prices, although neither is a
// mathematical root within msheet's explicitly retained upper bound of 1e10.
const upperBoundDivergences = [
  ["1E-60", "#NUM!", 621094156.6856],
  ["1E-100", "#NUM!", 621094156.6856],
] as const;

it("pins the two known ODDFYIELD upper-bound divergences", () => expect(upperBoundDivergences).toHaveLength(2));
it.each(upperBoundDivergences)("known divergence: msheet-defined #NUM! above 1e10 at price %s", (price, msheet, excel) => {
  const actual = value(`ODDFYIELD(DATE(2024,3,1),DATE(2026,7,15),DATE(2024,1,20),DATE(2024,7,15),0,${price},100,2,0)`);
  expect(actual).toBe(msheet);
  expect(matches(actual, excel)).toBe(false);
});
