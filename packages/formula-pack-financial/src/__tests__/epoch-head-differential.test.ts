import {expectOddCouponExcel} from "./odd-coupon-test-utils";
import {expect, it} from "vitest";
import {runAuditCase, approx, err, ErrorType} from "./harness";
import {HEAD_CASES, HEAD_FAMILY_COUNTS} from "./epoch-head-fixture";

it("pins the frozen HEAD differential collection", () => {
  expect(HEAD_CASES).toHaveLength(2700);
  const counts = new Map<string, number>();
  for (const [family] of HEAD_CASES) counts.set(family, (counts.get(family) ?? 0) + 1);
  expect(counts.size).toBe(18);
  expect(Object.fromEntries(counts)).toEqual(HEAD_FAMILY_COUNTS);
  for (const count of counts.values()) expect(count).toBe(150);
});

it.each(HEAD_CASES)("frozen HEAD %s: %s", (_family, formula, expected) => {
  if (["ODDFPRICE", "ODDFYIELD", "ODDLPRICE", "ODDLYIELD"].includes(_family)) {
    expectOddCouponExcel(formula, expected);
    return;
  }
  // ACCRINT literals follow the reviewed model within 1e-9 relative precision.
  runAuditCase({formula, expected: typeof expected === "string" ? err(expected as ErrorType)
    : _family === "ACCRINT" ? approx(expected, 15) : expected});
});
