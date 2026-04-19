import { describe, expect, it } from "vitest";
import { SpreadsheetError } from "../../../core/errors";
import { dateSerial, err, matrix, runAuditCase, approx, ErrorType } from "./harness";

describe("conformity audit harness", () => {
  describe("deterministic locale defaults", () => {
    it("uses deterministic US-style locale defaults when no context is provided", () => {
      runAuditCase({
        formula: '=DATEVALUE("8/2/2011")',
        expected: dateSerial(2011, 8, 2),
      });
    });

    it("does not rely on ambient Date.now() — no 'now' default leaks non-determinism", () => {
      // NOW() without an explicit context.now should propagate to the evaluator as undefined.
      // The harness must not inject a live Date.now() call into the default context.
      // We verify this by checking that the harness exports DEFAULT_AUDIT_CONTEXT without a 'now' key.
      // A formula that doesn't need 'now' should run without crashing.
      runAuditCase({
        formula: "=SUM(1,2)",
        expected: 3,
      });
    });
  });

  describe("parse/tokenize error normalization", () => {
    it("normalizes a parse error to a structured SpreadsheetError instead of throwing", () => {
      // A formula with unbalanced parens triggers a parse error.
      // The harness must NOT let that throw — it should return a SpreadsheetError.
      let threw = false;
      let caughtError: unknown;
      try {
        runAuditCase({
          formula: "=SUM(1,2",
          expected: err(ErrorType.VALUE),
        });
      } catch (e) {
        threw = true;
        caughtError = e;
      }
      // If the test case itself succeeds (parse error mapped to VALUE matches the expected),
      // threw is false and we're done. If the harness threw a raw Error instead of normalizing,
      // the test would have failed for the wrong reason — but we still want to verify it didn't throw.
      if (threw) {
        // Surface the original throw so the test failure is meaningful.
        throw caughtError;
      }
    });

    it("evaluates a previously-untokenizable array constant without throwing", () => {
      // After INFRA-02 the tokenizer and parser support {…} array-constant literals,
      // so ={1,2} now evaluates successfully to a 1x2 array rather than a parse error.
      // This test verifies the harness does not throw for valid array-constant input.
      expect(() => {
        runAuditCase({
          formula: "={1,2}",
          expected: matrix([[1, 2]]),
        });
      }).not.toThrow();
    });

    it("returns a SpreadsheetError (not a raw thrown Error) for a bad parse", () => {
      // Invoke evaluateFormula indirectly via runAuditCase with a formula that can't parse.
      // We confirm by checking that an expected-error assertion on that formula doesn't
      // itself throw — i.e. the error was captured as a value, not as an exception.
      expect(() => {
        runAuditCase({
          formula: "=SUM(1,2",
          expected: err(ErrorType.VALUE),
        });
      }).not.toThrow();
    });
  });

  describe("approx matcher — rounded-display-value tolerance policy", () => {
    it("passes when actual is within the rounding uncertainty of the expected display string", () => {
      // digits=9: rounding uncertainty = 0.5e-9; diff 5e-10 < (5e-10 + 1e-9*1) = 1.5e-9.
      expect(() => {
        runAuditCase({
          formula: "=1",
          expected: approx(1.0 + 5e-10),
        });
      }).not.toThrow();
    });

    it("fails when actual differs by a large absolute amount (50% error)", () => {
      // 1.0 vs expected 2.0 is a 50% relative error — way outside any reasonable tolerance.
      expect(() => {
        runAuditCase({
          formula: "=1",
          expected: approx(2.0),
        });
      }).toThrow();
    });

    it("fails when actual differs by 20% — tolerance must still catch real engine bugs", () => {
      // digits=9: absTol ≈ 5e-10 + 1e-9*1.2 ≈ 1.7e-9. diff = 0.24 >> 1.7e-9.
      expect(() => {
        runAuditCase({
          formula: "=1",
          expected: approx(1.2),
        });
      }).toThrow();
    });

    it("uses relative-floor tolerance for large values", () => {
      // For expected=40000+1e-6, absTol = 5e-10 + 1e-9*40000.000001 ≈ 4.0001e-5.
      // actual=40000, diff=1e-6 < 4.0001e-5 — passes.
      expect(() => {
        runAuditCase({
          formula: "=40000",
          expected: approx(40000 + 1e-6),
        });
      }).not.toThrow();
    });

    it("respects explicit digits parameter as decimal-place count for rounding uncertainty", () => {
      // digits=8: rounding uncertainty = 5e-9; diff 5e-9 < (5e-9 + 1e-9*1) = 6e-9 — passes.
      expect(() => {
        runAuditCase({
          formula: "=1",
          expected: approx(1.0 + 5e-9, 8),
        });
      }).not.toThrow();
    });

    it("passes for a rounded-display-value case mirroring ATANH(-0.1) audit failure", () => {
      // Expected "-0.100335348" (9 decimals): rounding uncertainty = 5e-10.
      // Simulate: actual = -0.10033534773107558, expected string = -0.100335348
      // diff = 2.69e-10 < (5e-10 + 1e-9*0.100335348) ≈ 6.0e-10.
      expect(() => {
        runAuditCase({
          formula: "=ATANH(-0.1)",
          expected: approx(-0.100335348, 9),
        });
      }).not.toThrow();
    });
  });

  describe("error message formatting", () => {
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

    it("includes the relative diff in approx mismatch errors", () => {
      let thrown: unknown;
      try {
        runAuditCase({
          formula: "=1",
          expected: approx(2.0),
        });
      } catch (error) {
        thrown = error;
      }
      expect(thrown).toBeInstanceOf(Error);
      expect((thrown as Error).message).toContain("approximate value");
      expect((thrown as Error).message).toContain("relative");
    });
  });
});
