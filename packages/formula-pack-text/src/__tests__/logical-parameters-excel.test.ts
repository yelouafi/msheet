import {it} from "vitest";
import {runAuditCase, err, ErrorType} from "./harness";

// Excel logical-parameter rule, L0b/loc11 (2026-11-04).
it.each([
  ['=TEXTJOIN("-","TRUE","a","","b")', 'a-b'],
  ['=TEXTJOIN("-","a","a","","b")', err(ErrorType.VALUE)],
  ['=TEXTJOIN("-","FALSE","a","","b")', 'a--b'],
  ['=TEXTJOIN("-",{#N/A,TRUE},"a","b")', err(ErrorType.NA)],
] as const)("Excel logical parameter %s", (formula, expected) => runAuditCase({formula,
  cells: {"0,0": "2,5", "2,0": 2.5, "9,0": "FALSE"}, expected}));
