import { describe, expect, it } from "vitest";
import { dateSerial, matrix, runAuditCase } from "./harness";

describe("conformity audit harness", () => {
  it("uses deterministic US-style locale defaults when no context is provided", () => {
    runAuditCase({
      formula: '=DATEVALUE("8/2/2011")',
      expected: dateSerial(2011, 8, 2),
    });
  });

  it("includes the conformity target and actual scalar in matrix mismatch errors", () => {
    let thrown: unknown;

    try {
      runAuditCase({
        formula: "=SUM(1,2)",
        expected: matrix([[3]]),
        conformityTarget: "browser-policy",
      });
    } catch (error) {
      thrown = error;
    }

    expect(thrown).toBeInstanceOf(Error);
    expect((thrown as Error).message).toContain("target: browser-policy");
    expect((thrown as Error).message).toContain("got 3");
  });
});
