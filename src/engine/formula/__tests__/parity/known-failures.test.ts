import { describe, it } from "vitest";
import { ErrorType } from "../../../core/errors";
import { err, runAuditCase, type AuditFormulaCase } from "../conformity-audit/harness";

type NamedKnownFailureCase = [description: string, spec: AuditFormulaCase];

function runKnownFailures(cases: NamedKnownFailureCase[]) {
  cases.forEach(([description, spec]) => {
    it.fails(description, () => {
      runAuditCase(spec);
    });
  });
}

describe("known Excel parity failures", () => {
  describe("TIME", () => {
    runKnownFailures([
      [
        "should return #NUM! when an argument exceeds Excel's documented 32767 limit",
        {
          formula: "=TIME(32768,0,0)",
          expected: err(ErrorType.NUM),
        },
      ],
    ]);
  });

  describe("ISEVEN / ISODD", () => {
    runKnownFailures([
      [
        "ISEVEN should reject numeric text as nonnumeric input",
        {
          formula: '=ISEVEN("2")',
          expected: err(ErrorType.VALUE),
        },
      ],
      [
        "ISEVEN should reject booleans as nonnumeric input",
        {
          formula: "=ISEVEN(TRUE)",
          expected: err(ErrorType.VALUE),
        },
      ],
      [
        "ISODD should reject numeric text as nonnumeric input",
        {
          formula: '=ISODD("3")',
          expected: err(ErrorType.VALUE),
        },
      ],
    ]);
  });

  describe("IFERROR / IFNA blank fallback cells", () => {
    runKnownFailures([
      [
        "IFERROR should treat a blank fallback cell as an empty string",
        {
          formula: "=IFERROR(1/0,A1)",
          cells: {},
          expected: "",
        },
      ],
      [
        "IFNA should treat a blank fallback cell as an empty string",
        {
          formula: "=IFNA(NA(),A1)",
          cells: {},
          expected: "",
        },
      ],
    ]);
  });

  describe("TEXTSPLIT match_mode", () => {
    runKnownFailures([
      [
        "should honor case-insensitive delimiter matching when match_mode=1",
        {
          formula: '=COLUMNS(TEXTSPLIT("A-b","a","|",0,1))',
          expected: 2,
        },
      ],
    ]);
  });

  describe("CHOOSE array selector", () => {
    runKnownFailures([
      [
        "should broadcast an array-valued index_num",
        {
          formula: '=COLUMNS(CHOOSE({1,2},"a","b"))',
          expected: 2,
        },
      ],
    ]);
  });

  describe("INDIRECT R1C1 mode", () => {
    runKnownFailures([
      [
        "should resolve R1C1 references when a1=FALSE",
        {
          formula: '=INDIRECT("R1C1",FALSE)',
          cells: { "0,0": 42 },
          expected: 42,
        },
      ],
    ]);
  });

  describe("POWER error mapping", () => {
    runKnownFailures([
      [
        "should return #NUM! for a negative base raised to a fractional exponent",
        {
          formula: "=POWER(-1,0.5)",
          expected: err(ErrorType.NUM),
        },
      ],
      [
        "should return #NUM! for numeric overflow",
        {
          formula: "=POWER(10,400)",
          expected: err(ErrorType.NUM),
        },
      ],
    ]);
  });
});
