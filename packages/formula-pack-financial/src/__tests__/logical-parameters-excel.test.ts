import {it} from "vitest";
import {runAuditCase, err, approx, ErrorType} from "./harness";

// Excel logical-parameter rule, L0b/loc11 (2026-11-04).
it.each([
  ['=VDB(100,0,5,0,1,2,"a")', err(ErrorType.VALUE)],
  ['=VDB(100,0,5,0,1,2,#N/A)', err(ErrorType.NA)],
  ['=VDB(100,0,5,0,1,2,{#N/A,TRUE})', err(ErrorType.NA)],
  ['=VDB(100,0,5,0,1,2,{"TRUE",#N/A})', 40],
  ['=VDB(100,0,5,0,1,2,"FALSE")', 40],
  ['=VDB(100,0,5,4,5,2,"FALSE")', approx(10.8, 6)],
  ['=VDB(100,0,5,4,5,2,"TRUE")', approx(5.184, 6)],
] as const)("Excel logical parameter %s", (formula, expected) => runAuditCase({formula,
  cells: {"0,0": "2,5", "2,0": 2.5, "9,0": "FALSE"}, expected}));
