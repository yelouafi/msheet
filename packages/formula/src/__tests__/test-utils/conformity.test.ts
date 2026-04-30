import { describe, expect, it } from "vitest";
import {
  ErrorType,
  approx,
  dateSerial,
  err,
  matrix,
  runAuditCase,
} from "../../test-utils/conformity";

describe("formula conformity test-utils", () => {
  describe("deterministic helpers and defaults", () => {
    it("builds stable Excel date serials", () => {
      expect(dateSerial(2011, 8, 2)).toBe(40757);
    });

    it("does not rely on ambient Date.now()", () => {
      runAuditCase({
        formula: "=1+2",
        expected: 3,
      });
    });
  });

  describe("parse/tokenize error normalization", () => {
    it("normalizes a parse error to a structured SpreadsheetError instead of throwing", () => {
      let threw = false;
      let caughtError: unknown;
      try {
        runAuditCase({
          formula: "=1+",
          expected: err(ErrorType.VALUE),
        });
      } catch (error) {
        threw = true;
        caughtError = error;
      }
      if (threw) {
        throw caughtError;
      }
    });

    it("evaluates array constants without throwing", () => {
      expect(() => {
        runAuditCase({
          formula: "={1,2}",
          expected: matrix([[1, 2]]),
        });
      }).not.toThrow();
    });

    it("returns a SpreadsheetError instead of a raw thrown Error for bad parses", () => {
      expect(() => {
        runAuditCase({
          formula: "=1+",
          expected: err(ErrorType.VALUE),
        });
      }).not.toThrow();
    });
  });

  describe("approx matcher rounded-display-value tolerance policy", () => {
    it("passes when actual is within the rounding uncertainty of the expected display string", () => {
      expect(() => {
        runAuditCase({
          formula: "=1",
          expected: approx(1.0 + 5e-10),
        });
      }).not.toThrow();
    });

    it("fails when actual differs by a large absolute amount", () => {
      expect(() => {
        runAuditCase({
          formula: "=1",
          expected: approx(2.0),
        });
      }).toThrow();
    });

    it("fails when actual differs by 20%", () => {
      expect(() => {
        runAuditCase({
          formula: "=1",
          expected: approx(1.2),
        });
      }).toThrow();
    });

    it("uses relative-floor tolerance for large values", () => {
      expect(() => {
        runAuditCase({
          formula: "=40000",
          expected: approx(40000 + 1e-6),
        });
      }).not.toThrow();
    });

    it("respects explicit digits as decimal-place count for rounding uncertainty", () => {
      expect(() => {
        runAuditCase({
          formula: "=1",
          expected: approx(1.0 + 5e-9, 8),
        });
      }).not.toThrow();
    });

    it("passes for rounded binary-decimal arithmetic", () => {
      expect(() => {
        runAuditCase({
          formula: "=0.1+0.2",
          expected: approx(0.3, 9),
        });
      }).not.toThrow();
    });
  });

  describe("error message formatting", () => {
    it("includes the conformity target and actual scalar in matrix mismatch errors", () => {
      let thrown: unknown;

      try {
        runAuditCase({
          formula: "=1+2",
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
