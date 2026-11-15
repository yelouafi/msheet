import {expect, it} from "vitest";
import {approx, runAuditCase} from "./harness";

// COUP-EOM rule 2, Excel for Mac probes; positive YEARFRAC even for reversed dates.
const cases = [
  ["YEARFRAC(DATE(2023,2,28),DATE(2023,5,31),0)*360", 91],
  ["YEARFRAC(DATE(2024,2,29),DATE(2024,8,31),0)*360", 181],
  ["YEARFRAC(DATE(2023,2,28),DATE(2023,3,31),0)*360", 31],
  ["YEARFRAC(DATE(2023,5,31),DATE(2023,2,28),0)*360", 91],
  ["YEARFRAC(DATE(2023,2,28),DATE(2024,5,31),0)*360", 451],
  ["YEARFRAC(DATE(2024,8,31),DATE(2024,2,29),0)*360", 181],
  ["YEARFRAC(DATE(2023,4,30),DATE(2023,5,31),0)*360", 30],
  ["YEARFRAC(DATE(2023,1,31),DATE(2023,5,31),0)*360", 120],
  ["YEARFRAC(DATE(2024,2,28),DATE(2024,8,31),0)*360", 183],
  ["DAYS360(DATE(2023,2,28),DATE(2023,5,31))", 90],
  ["DAYS360(DATE(2024,2,29),DATE(2024,8,31))", 180],
] as const;

it("YEARFRAC real-February ordering and unchanged DAYS360 Excel ordering", () => {
  expect(cases).toHaveLength(11);
  const failures = [];
  for (const [formula, expected] of cases) {
    try { runAuditCase({formula, expected: approx(expected, 8)}); }
    catch (error) { failures.push(String(error)); }
  }
  expect(failures).toEqual([]);
});

it("YEARFRAC returns unsigned fractions in every basis when dates reverse", () => {
  // One non-leap year: 365 actual days; literal basis-2 fraction is 365/360.
  const fractions = [[0, 1], [1, 1], [2, 1.0138888888888888], [3, 1], [4, 1]] as const;
  expect(fractions).toHaveLength(5);
  const failures = [];
  for (const [basis, expected] of fractions) {
    for (const [start, end] of [[2023, 2024], [2024, 2023]]) {
      const formula = `YEARFRAC(DATE(${start},1,1),DATE(${end},1,1),${basis})`;
      try { runAuditCase({formula, expected}); }
      catch (error) { failures.push(String(error)); }
    }
  }
  expect(failures).toEqual([]);
});
