import { describe, expect, it } from "vitest";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { numberBackend, numericToApproxNumber } from "@msheet/core/numeric";
import { applyWorkbookCellArithmeticOperation } from "../cell-arithmetic";

function number(value: number) {
  return numberBackend.fromNumber(value);
}

describe("workbook cell arithmetic", () => {
  it.each([
    ["add", 14],
    ["subtract", 6],
    ["multiply", 40],
    ["divide", 2.5],
  ] as const)("applies %s with the configured numeric backend", (operation, expected) => {
    const result = applyWorkbookCellArithmeticOperation(
      number(10),
      number(4),
      operation,
      numberBackend,
    );

    expect(numericToApproxNumber(result as ReturnType<typeof number>)).toBe(expected);
  });

  it("treats blank operands as zero and returns spreadsheet errors", () => {
    expect(numericToApproxNumber(applyWorkbookCellArithmeticOperation(
      undefined,
      number(4),
      "add",
      numberBackend,
    ) as ReturnType<typeof number>)).toBe(4);

    expect(applyWorkbookCellArithmeticOperation(
      number(4),
      null,
      "divide",
      numberBackend,
    )).toMatchObject({ type: ErrorType.DIV0 });
    expect(applyWorkbookCellArithmeticOperation(
      "text",
      number(4),
      "add",
      numberBackend,
    )).toEqual(new SpreadsheetError(ErrorType.VALUE));
  });
});
