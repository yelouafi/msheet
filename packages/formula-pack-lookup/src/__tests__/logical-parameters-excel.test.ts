import {it} from "vitest";
import {runAuditCase, err, ErrorType} from "./harness";

// Excel logical-parameter rule, L0b/loc11 (2026-11-04).
it.each([
  ['=VLOOKUP(2.5,A3,1,"TRUE")', 2.5], ['=VLOOKUP(2.5,A3,1,A10)', 2.5],
  ['=VLOOKUP(2.5,A3,1,"a")', err(ErrorType.VALUE)],
  ['=VLOOKUP(2.5,A3,1,"1")', err(ErrorType.VALUE)], ['=VLOOKUP(2.5,A3,1,"")', err(ErrorType.VALUE)],
  ['=VLOOKUP(2.5,A3,1,"0")', err(ErrorType.VALUE)], ['=VLOOKUP(2.4,A3,1,"0")', err(ErrorType.VALUE)],
  ['=VLOOKUP(2.4,A3,1,"TRUE")', err(ErrorType.NA)], ['=MATCH(2.5,A3,"0")', 1],
  ['=HLOOKUP(2.5,A3,1,"FALSE")', 2.5], ['=HLOOKUP(2.5,A3,1,"a")', err(ErrorType.VALUE)],
] as const)("Excel logical parameter %s", (formula, expected) => runAuditCase({formula,
  cells: {"0,0": "2,5", "2,0": 2.5, "9,0": "FALSE"}, expected}));

it.each([
  ['=VLOOKUP(2,{1;3},1,"TRUE")', 1],
  ['=VLOOKUP(2,{1;3},1,"FALSE")', err(ErrorType.NA)],
  ['=VLOOKUP(2,{1;3},1,A10)', err(ErrorType.NA)],
  ['=HLOOKUP(2,{1,3},1,"TRUE")', 1],
  ['=HLOOKUP(2,{1,3},1,"FALSE")', err(ErrorType.NA)],
  ['=HLOOKUP(2,{1,3},1,A10)', err(ErrorType.NA)],
] as const)("distinguishes exact from approximate logical text: %s", (formula, expected) => {
  runAuditCase({formula, cells: {"9,0": "FALSE"}, expected});
});
