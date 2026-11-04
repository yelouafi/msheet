import {it} from "vitest";
import {runAuditCase, err, ErrorType} from "./harness";

// Excel logical-parameter rule, L0b/loc11 (2026-11-04).
it.each([
  ['=INDIRECT("A3","TRUE")', 2.5], ['=INDIRECT("A3","a")', err(ErrorType.VALUE)],
  ['=ADDRESS(1,1,1,"a")', err(ErrorType.VALUE)], ['=ADDRESS(1,1,1,"FALSE")', 'R1C1'],
  ['=INDIRECT("A3",#N/A)', err(ErrorType.NA)], ['=INDIRECT("A3",{#N/A,TRUE})', err(ErrorType.NA)],
] as const)("Excel logical parameter %s", (formula, expected) => runAuditCase({formula,
  cells: {"0,0": "2,5", "2,0": 2.5, "9,0": "FALSE"}, expected}));
