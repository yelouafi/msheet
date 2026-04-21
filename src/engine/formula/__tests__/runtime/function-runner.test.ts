import { describe, expect, it } from "vitest";
import type { ASTNode } from "../../ast";
import { parse } from "../../parser";
import { tokenize } from "../../tokenizer";
import type { EvalContext } from "../../evaluator";
import { createVectorizedFunctionImplementation } from "../../function-runner";
import { createArrayValue, isArrayValue, type FormulaResult } from "../../reference-value";
import { SpreadsheetError, ErrorType, isError } from "../../../core/errors";
import type { CellValue } from "../../../core/types";
import { numberBackend } from "../../../numeric";
import { unwrapCellValue } from "../../../../test-utils/cell-values";

function makeContext(): EvalContext {
  return {
    currentSheet: "Sheet1",
    currentCell: { row: 0, col: 0 },
    numeric: numberBackend,
    getCellValue: () => null,
    getRangeValues: () => [],
  };
}

function parseNode(source: string): ASTNode {
  return parse(tokenize(source));
}

function numeric(value: number): CellValue {
  return numberBackend.fromNumber(value);
}

function unwrapMatrix(values: CellValue[][]) {
  return values.map((row) => row.map((value) => unwrapCellValue(value)));
}

describe("shared function runner", () => {
  it("broadcasts optional defaults across array inputs", () => {
    const arrayNode = parseNode("A1:A2");
    const arrayValue = createArrayValue({
      height: 2,
      width: 1,
      values: [[numeric(1)], [numeric(2)]],
    });
    const impl = createVectorizedFunctionImplementation({
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 10 },
      ],
      implementation: ([value, extra], ctx) => (
        ctx.numeric.fromNumber((value as number) + (extra as number))
      ),
    });

    const result = impl(
      [arrayNode],
      makeContext(),
      (node) => (node === arrayNode ? arrayValue : null),
    );

    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected an array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[11], [12]]);
  });

  it("returns #VALUE! when lifted argument shapes do not match", () => {
    const leftNode = parseNode("A1:A2");
    const rightNode = parseNode("B1:C1");
    const leftValue = createArrayValue({
      height: 2,
      width: 1,
      values: [[numeric(1)], [numeric(2)]],
    });
    const rightValue = createArrayValue({
      height: 1,
      width: 2,
      values: [[numeric(10), numeric(20)]],
    });
    const impl = createVectorizedFunctionImplementation({
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
      ],
      implementation: ([left, right], ctx) => (
        ctx.numeric.fromNumber((left as number) + (right as number))
      ),
    });

    const values = new Map<ASTNode, FormulaResult>([
      [leftNode, leftValue],
      [rightNode, rightValue],
    ]);
    const result = impl(
      [leftNode, rightNode],
      makeContext(),
      (node) => values.get(node) ?? null,
    );

    expect(result).toBeInstanceOf(SpreadsheetError);
    expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
  });

  it("surfaces per-cell coercion errors for vectorized scalar functions", () => {
    const arrayNode = parseNode("A1:A2");
    const arrayValue = createArrayValue({
      height: 2,
      width: 1,
      values: [[numeric(2)], [numeric(-1)]],
    });
    const impl = createVectorizedFunctionImplementation({
      parameters: [{ kind: "non-negative-truncated" }],
      implementation: ([value], ctx) => ctx.numeric.fromNumber(value as number),
    });

    const result = impl(
      [arrayNode],
      makeContext(),
      (node) => (node === arrayNode ? arrayValue : null),
    );

    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected an array result");
    }
    expect(unwrapCellValue(result.values[0]?.[0] ?? null)).toBe(2);
    expect(result.values[1]?.[0]).toBeInstanceOf(SpreadsheetError);
    expect((result.values[1]?.[0] as SpreadsheetError).type).toBe(ErrorType.NUM);
  });

  it("passes scalar error cells through when error propagation is disabled", () => {
    const arrayNode = parseNode("A1:A2");
    const arrayValue = createArrayValue({
      height: 2,
      width: 1,
      values: [[new SpreadsheetError(ErrorType.DIV0)], [numeric(2)]],
    });
    const impl = createVectorizedFunctionImplementation({
      parameters: [{}],
      propagateErrors: false,
      implementation: ([value]) => isError(value as CellValue),
    });

    const result = impl(
      [arrayNode],
      makeContext(),
      (node) => (node === arrayNode ? arrayValue : null),
    );

    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected an array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[true], [false]]);
  });

  it("rejects booleans and text for strict approx-number parameters", () => {
    const arrayNode = parseNode("A1:A3");
    const arrayValue = createArrayValue({
      height: 3,
      width: 1,
      values: [[numeric(2)], [true], ["3"]],
    });
    const impl = createVectorizedFunctionImplementation({
      parameters: [{ kind: "strict-approx-number" }],
      implementation: ([value], ctx) => ctx.numeric.fromNumber(value as number),
    });

    const result = impl(
      [arrayNode],
      makeContext(),
      (node) => (node === arrayNode ? arrayValue : null),
    );

    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected an array result");
    }
    expect(unwrapCellValue(result.values[0]?.[0] ?? null)).toBe(2);
    expect(result.values[1]?.[0]).toBeInstanceOf(SpreadsheetError);
    expect((result.values[1]?.[0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
    expect(result.values[2]?.[0]).toBeInstanceOf(SpreadsheetError);
    expect((result.values[2]?.[0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
  });
});
