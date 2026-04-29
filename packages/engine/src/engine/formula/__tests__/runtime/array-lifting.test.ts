import { describe, expect, it, vi } from "vitest";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { numberBackend } from "@msheet/core/numeric";
import { unwrapCellValue } from "../../../../test-utils/cell-values";
import {
  createLiftedArrayValue,
  getLiftedElement,
  liftBinary,
  liftQuinary,
  liftQuaternary,
  liftTernary,
  liftUnary,
  resolveArrayLiftShape,
} from "../../array-lifting";
import {
  createArrayValue,
  createReferenceValue,
  isArrayValue,
} from "../../reference-value";

function numeric(value: number) {
  return numberBackend.fromNumber(value);
}

function unwrapMatrix(values: ReturnType<typeof createArrayValue>["values"]) {
  return values.map((row) => row.map((cell) => unwrapCellValue(cell ?? null)));
}

describe("array lifting helpers", () => {
  it("resolves scalar-only inputs without creating a lift shape", () => {
    expect(resolveArrayLiftShape(["x", true, null])).toBeNull();
  });

  it("uses the shared shape for scalar plus array and same-shape array inputs", () => {
    const reference = createReferenceValue({
      sheet: "Sheet1",
      startRow: 0,
      startCol: 0,
      height: 2,
      width: 1,
      values: [[numeric(1)], [numeric(2)]],
    });
    const array = createArrayValue({
      height: 2,
      width: 1,
      values: [["a"], ["b"]],
    });

    expect(resolveArrayLiftShape([reference, "suffix"])).toEqual({ height: 2, width: 1 });
    expect(resolveArrayLiftShape([reference, array])).toEqual({ height: 2, width: 1 });
  });

  it("rejects mismatched non-scalar array shapes", () => {
    const left = createReferenceValue({
      sheet: "Sheet1",
      startRow: 0,
      startCol: 0,
      height: 2,
      width: 1,
      values: [[numeric(1)], [numeric(2)]],
    });
    const right = createArrayValue({
      height: 1,
      width: 2,
      values: [[numeric(1), numeric(2)]],
    });

    const result = resolveArrayLiftShape([left, right]);
    expect(result).toBeInstanceOf(SpreadsheetError);
    expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
  });

  it("extracts elements from both scalar and array-like values", () => {
    const array = createArrayValue({
      height: 2,
      width: 2,
      values: [
        ["a", "b"],
        ["c", "d"],
      ],
    });

    expect(getLiftedElement("x", 1, 1)).toBe("x");
    expect(getLiftedElement(array, 1, 0)).toBe("c");
  });

  it("creates computed arrays from mapped positions", () => {
    const result = createLiftedArrayValue(
      { height: 2, width: 2 },
      ({ rowIndex, colIndex }) => `${rowIndex},${colIndex}`,
    );

    expect(unwrapMatrix(result.values)).toEqual([
      ["0,0", "0,1"],
      ["1,0", "1,1"],
    ]);
  });

  it("preserves scalar outputs when no lifted operands are array-like", () => {
    expect(liftUnary("hello", (value) => `${value}!`)).toBe("hello!");
  });

  it("lifts unary mappings over arrays and propagates element errors by default", () => {
    const error = new SpreadsheetError(ErrorType.NA);
    const input = createArrayValue({
      height: 2,
      width: 1,
      values: [["foo"], [error]],
    });
    const mapCell = vi.fn((value) => `${value}`.toUpperCase());

    const result = liftUnary(input, mapCell);

    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected an array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([
      ["FOO"],
      [error],
    ]);
    expect(mapCell).toHaveBeenCalledTimes(1);
  });

  it("broadcasts scalar operands across lifted binary mappings", () => {
    const input = createReferenceValue({
      sheet: "Sheet1",
      startRow: 0,
      startCol: 0,
      height: 2,
      width: 1,
      values: [["a"], ["b"]],
    });

    const result = liftBinary(input, "!", (left, right) => `${left}${right}`);

    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected an array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([
      ["a!"],
      ["b!"],
    ]);
  });

  it("maps same-shape arrays element-wise and returns #VALUE! for shape mismatches", () => {
    const left = createArrayValue({
      height: 2,
      width: 1,
      values: [["a"], ["b"]],
    });
    const right = createArrayValue({
      height: 2,
      width: 1,
      values: [["1"], ["2"]],
    });
    const mismatch = createArrayValue({
      height: 1,
      width: 2,
      values: [["x", "y"]],
    });

    const result = liftBinary(left, right, (a, b) => `${a}${b}`);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected an array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([["a1"], ["b2"]]);

    const mismatchResult = liftBinary(left, mismatch, (a) => a);
    expect(mismatchResult).toBeInstanceOf(SpreadsheetError);
    expect((mismatchResult as SpreadsheetError).type).toBe(ErrorType.VALUE);
  });

  it("lets callers opt out of automatic error propagation for ternary lifting", () => {
    const error = new SpreadsheetError(ErrorType.NA);
    const first = createArrayValue({
      height: 2,
      width: 1,
      values: [[error], ["ok"]],
    });

    const result = liftTernary(
      first,
      "x",
      "y",
      (value) => value instanceof SpreadsheetError,
      { propagateErrors: false },
    );

    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected an array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([
      [true],
      [false],
    ]);
  });

  it("lifts quaternary mappings across mixed scalar and array operands", () => {
    const first = createArrayValue({
      height: 2,
      width: 1,
      values: [["a"], ["b"]],
    });
    const third = createArrayValue({
      height: 2,
      width: 1,
      values: [["1"], ["2"]],
    });

    const result = liftQuaternary(first, "x", third, "!", (a, b, c, d) => `${a}${b}${c}${d}`);

    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected an array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([
      ["ax1!"],
      ["bx2!"],
    ]);
  });

  it("lifts quinary mappings across mixed scalar and array operands", () => {
    const first = createArrayValue({
      height: 2,
      width: 1,
      values: [["a"], ["b"]],
    });
    const third = createArrayValue({
      height: 2,
      width: 1,
      values: [["1"], ["2"]],
    });

    const result = liftQuinary(
      first,
      "x",
      third,
      "!",
      "?",
      (a, b, c, d, e) => `${a}${b}${c}${d}${e}`,
    );

    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected an array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([
      ["ax1!?"],
      ["bx2!?"],
    ]);
  });
});
