import {expect, it} from "vitest";
import {runAuditCase, err, ErrorType} from "./harness";
import {HEAD_BOUNDARY_CASES} from "./epoch-head-boundary-fixture";

it("pins the supplemental HEAD boundary collection", () => {
  expect(HEAD_BOUNDARY_CASES).toHaveLength(360);
  const counts = new Map<string, number>();
  for (const [family] of HEAD_BOUNDARY_CASES) counts.set(family, (counts.get(family) ?? 0) + 1);
  expect(counts.size).toBe(24);
  for (const count of counts.values()) expect(count).toBe(15);
});

it.each(HEAD_BOUNDARY_CASES)("frozen HEAD boundary %s: %s", (_family, formula, expected) => {
  runAuditCase({formula, expected: typeof expected === "string" ? err(expected as ErrorType) : expected});
});
