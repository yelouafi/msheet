import {it} from "vitest";
import {runAuditCase, matrix} from "./harness";
it("keeps UNIQUE numeric identities canonical and distinct from formula text", () => {
 runAuditCase({formula: 'UNIQUE({1E20;1E20})', expected: matrix([[1E20]])});
 runAuditCase({formula: 'UNIQUE({1E-7;1E-7;"1E+20";1E20})', expected: matrix([[1E-7], ["1E+20"], [1E20]])});
});

it("keeps two UNIQUE identities that share 14-digit formula text", () => {
 runAuditCase({
  formula: 'UNIQUE({1.23456789012341E100;1.23456789012342E100})',
  expected: matrix([[1.23456789012341E100], [1.23456789012342E100]]),
 });
});
