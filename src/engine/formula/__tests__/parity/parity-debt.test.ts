import { describe, it } from "vitest";
import { ErrorType } from "../../../core/errors";
import {
  approx,
  err,
  runAuditCase,
  type AuditFormulaCase,
} from "../conformity-audit/harness";

type NamedDebtCase = [description: string, spec: AuditFormulaCase];

function runDebtCases(cases: NamedDebtCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => {
      runAuditCase(spec);
    });
  });
}

describe("formula parity debt", () => {
  describe("batch 4 text gaps", () => {
    runDebtCases([
      [
        "ARABIC should reject invalid subtractive numerals",
        {
          formula: '=ARABIC("IM")',
          expected: err(ErrorType.VALUE),
        },
      ],
      [
        "LEFT should count a surrogate pair as one character",
        {
          formula: '=LEFT("😀x",1)',
          expected: "😀",
        },
      ],
      [
        "RIGHT should count a surrogate pair as one character",
        {
          formula: '=RIGHT("x😀",1)',
          expected: "😀",
        },
      ],
      [
        "MID should slice a surrogate pair as one character",
        {
          formula: '=MID("x😀y",2,1)',
          expected: "😀",
        },
      ],
      [
        "LEN should count a surrogate pair as one character",
        {
          formula: '=LEN("😀")',
          expected: 1,
        },
      ],
      [
        "REPLACE should replace a surrogate pair as one character",
        {
          formula: '=REPLACE("😀x",1,1,"Z")',
          expected: "Zx",
        },
      ],
      [
        "FIND should report positions using CV2 character counting",
        {
          formula: '=FIND("y","x😀y")',
          expected: 3,
        },
      ],
      [
        "SEARCH should report positions using CV2 character counting",
        {
          formula: '=SEARCH("y","x😀y")',
          expected: 3,
        },
      ],
    ]);
  });

  describe("batch 7 trig guard gaps", () => {
    runDebtCases([
      [
        "COTH should reject magnitudes at or above 2^27",
        {
          formula: "=COTH(134217728)",
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "CSCH should reject magnitudes at or above 2^27",
        {
          formula: "=CSCH(134217728)",
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "SECH should reject magnitudes at or above 2^27",
        {
          formula: "=SECH(134217728)",
          expected: err(ErrorType.NUM),
        },
      ],
    ]);
  });

  describe("batch 8 coefficient-shape gaps", () => {
    runDebtCases([
      [
        "SERIESSUM should accept array-constant coefficients, not just range references",
        {
          formula:
            "=SERIESSUM(0.785398163,0,2,{1,-0.5,0.041666667,-0.001388889})",
          expected: approx(0.707103, 6),
        },
      ],
    ]);
  });
});
