import {it} from "vitest";
import {runAuditCase, err, matrix, ErrorType} from "./harness";

// Excel logical-parameter rule, L0b/loc11 (2026-11-04).
it.each([
  ['=FIXED(1,0,"a")', err(ErrorType.VALUE)], ['=FIXED(1,0,#N/A)', err(ErrorType.NA)],
  ['=FIXED(1234,0,"TRUE")', '1234'], ['=FIXED(1234,0,"FALSE")', '1,234'],
  ['=FIXED(1,0,{#N/A,TRUE})', matrix([[err(ErrorType.NA), '1']])],
] as const)("Excel logical parameter %s", (formula, expected) => runAuditCase({formula,
  cells: {"0,0": "2,5", "2,0": 2.5, "9,0": "FALSE"}, expected}));
