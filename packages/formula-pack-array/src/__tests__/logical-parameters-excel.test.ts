import {it} from "vitest";
import {runAuditCase, err, matrix, ErrorType} from "./harness";

// Excel logical-parameter rule, L0b/loc11 (2026-11-04).
it.each([
  ['=RANDARRAY(1,1,1,1,"a")', err(ErrorType.VALUE)],
  ['=RANDARRAY(1,1,1,1,"TRUE")', matrix([[1]])],
  ['=TOCOL({1,2;3,4},0,"a")', err(ErrorType.VALUE)],
  ['=TOCOL({1,2;3,4},0,"TRUE")', matrix([[1],[3],[2],[4]])],
  ['=TOROW({1,2;3,4},0,"a")', err(ErrorType.VALUE)],
  ['=TOROW({1,2;3,4},0,"FALSE")', matrix([[1,2,3,4]])],
  ['=SORT({2,1;4,3},1,1,"a")', err(ErrorType.VALUE)],
  ['=SORT({2,1;4,3},1,1,"TRUE")', matrix([[1,2],[3,4]])],
  ['=UNIQUE(A1:A3,"a")', err(ErrorType.VALUE)],
  ['=UNIQUE({1;1;2},"FALSE","TRUE")', matrix([[2]])],
  ['=UNIQUE({1;1;2},FALSE,"a")', err(ErrorType.VALUE)],
  ['=TOCOL({1,2},0,#N/A)', err(ErrorType.NA)],
  ['=TOCOL({1,2},0,{#N/A,TRUE})', err(ErrorType.NA)],
] as const)("Excel logical parameter %s", (formula, expected) => runAuditCase({formula,
  cells: {"0,0": "2,5", "2,0": 2.5, "9,0": "FALSE"}, expected}));
