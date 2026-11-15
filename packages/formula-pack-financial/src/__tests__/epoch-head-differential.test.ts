import {expect, it} from "vitest";
import {runAuditCase, err, ErrorType} from "./harness";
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
  runAuditCase({formula, expected: typeof expected === "string" ? err(expected as ErrorType) : expected});
});
