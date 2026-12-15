import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "../../coercion";
import { describe, expect, it } from "vitest";
import type { ASTNode } from "../../ast";
import { parse } from "../../parser";
import { tokenize } from "../../tokenizer";
import type { EvalContext } from "../../eval-context";
import {
  createVectorizedFunctionImplementation,
  defineCollectedVectorizedFormulaFunction,
  defineVectorizedFormulaFunction,
  liftFormulaResults,
} from "../../function-runner";
import { createArrayValue, isArrayValue, type FormulaResult } from "../../reference-value";
import { SpreadsheetError, ErrorType, isError } from "@msheet/core/errors";
import type { CellValue } from "@msheet/core/types";
import { numberBackend } from "@msheet/core/numeric";
import { unwrapCellValue } from "../helpers/cell-values";
import { TEST_FORMULA_FUNCTION_REGISTRY } from "../helpers/function-registry";

function makeContext(): EvalContext {
  return {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    currentSheet: "Sheet1",
    currentCell: { row: 0, col: 0 },
    numeric: numberBackend,
    getCellValue: () => null,
    getRangeValues: () => [],
  };
}

function parseNode(source: string): ASTNode {
  return parse(tokenize(source), {
    functionRegistry: TEST_FORMULA_FUNCTION_REGISTRY,
  });
}

function numeric(value: number): CellValue {
  return numberBackend.fromNumber(value);
}

function unwrapMatrix(values: CellValue[][]) {
  return values.map((row) => row.map((value) => unwrapCellValue(value)));
}

describe("shared function runner", () => {
  it("shares eager argument order, defaults, errors and array charges with executable calls", () => {
    const definition = defineVectorizedFormulaFunction({id: "testadd", canonicalName: "TESTADD", category: "test",
      parameters: [{kind: "approx-number"}, {kind: "approx-number", optional: true, defaultValue: 10}]},
    ([left, right], ctx) => ctx.numeric.fromNumber((left as number) + (right as number)));
    if (!definition.compiledCall) throw Error("Missing compiled call");
    const first = parseNode("A1"), second = parseNode("B1");
    const omittedCall = parseNode("UNIQUE(A1,)");
    if (omittedCall.type !== "functionCall") throw Error("Missing omitted argument");
    const cases: readonly {nodes: ASTNode[]; values: FormulaResult[]; reads: number[]}[] = [
      {nodes: [first], values: [numeric(2)], reads: [0]},
      {nodes: [first, second], values: [new SpreadsheetError(ErrorType.REF), numeric(3)], reads: [0, 1]},
      {nodes: [first, second], values: [createArrayValue({height: 2, width: 1, values: [[numeric(2)], [numeric(4)]]}), numeric(3)], reads: [0, 1]},
      {nodes: [first, omittedCall.args[1]], values: [numeric(2), numeric(99)], reads: [0]},
      {nodes: [first, second, parseNode("C1")], values: [numeric(2), numeric(3), numeric(4)], reads: []},
    ];
    for (const {nodes, values, reads} of cases) {
      const run = (compiled: boolean) => {
        const events: string[] = [];
        const ctx = {...makeContext(), resources: {reserveArray: (height: number, width: number) => {
          events.push(`array:${height}:${width}`);
        }}};
        const read = (index: number) => {events.push(`read:${index}`); return values[index];};
        const result = compiled
          ? definition.compiledCall!.execute(nodes.map((node, index) => ({omitted: node.type === "omitted", evaluate: () => read(index)})), ctx)
          : definition.impl(nodes, ctx, node => read(nodes.indexOf(node)));
        return {result, events};
      };
      const expected = run(false), actual = run(true);
      expect(actual).toEqual(expected);
      expect(actual.events.filter(event => event.startsWith("read:"))).toEqual(reads.map(index => `read:${index}`));
    }
  });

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

  it("uses default values for explicit omitted arguments", () => {
    const call = parseNode("UNIQUE(A1:A2,)");
    if (call.type !== "functionCall") {
      throw new Error("Expected a function call");
    }

    const arrayNode = call.args[0];
    const omittedNode = call.args[1];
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
      [arrayNode, omittedNode],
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

  it("supports six-argument vectorized functions", () => {
    const firstNode = parseNode("A1:A2");
    const secondNode = parseNode("B1:B2");
    const thirdNode = parseNode("C1:C2");
    const fourthNode = parseNode("D1:D2");
    const fifthNode = parseNode("E1:E2");
    const sixthNode = parseNode("F1:F2");
    const values = new Map<ASTNode, FormulaResult>([
      [firstNode, createArrayValue({ height: 2, width: 1, values: [[numeric(1)], [numeric(2)]] })],
      [secondNode, createArrayValue({ height: 2, width: 1, values: [[numeric(10)], [numeric(20)]] })],
      [thirdNode, createArrayValue({ height: 2, width: 1, values: [[numeric(100)], [numeric(200)]] })],
      [fourthNode, createArrayValue({ height: 2, width: 1, values: [[numeric(1000)], [numeric(2000)]] })],
      [fifthNode, createArrayValue({ height: 2, width: 1, values: [[numeric(10000)], [numeric(20000)]] })],
      [sixthNode, createArrayValue({ height: 2, width: 1, values: [[numeric(100000)], [numeric(200000)]] })],
    ]);
    const impl = createVectorizedFunctionImplementation({
      parameters: Array.from({ length: 6 }, () => ({ kind: "approx-number" })),
      implementation: ([first, second, third, fourth, fifth, sixth], ctx) => (
        ctx.numeric.fromNumber(
          (first as number) +
          (second as number) +
          (third as number) +
          (fourth as number) +
          (fifth as number) +
          (sixth as number),
        )
      ),
    });

    const result = impl(
      [firstNode, secondNode, thirdNode, fourthNode, fifthNode, sixthNode],
      makeContext(),
      (node) => values.get(node) ?? null,
    );

    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected an array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[111111], [222222]]);
  });

  it("supports collected state before vectorization", () => {
    const valuesNode = parseNode("A1:A3");
    const factorNode = parseNode("B1:B2");
    const valuesArray = createArrayValue({
      height: 3,
      width: 1,
      values: [[numeric(1)], [numeric(2)], [numeric(3)]],
    });
    const factorArray = createArrayValue({
      height: 2,
      width: 1,
      values: [[numeric(10)], [numeric(20)]],
    });
    const definition = defineCollectedVectorizedFormulaFunction(
      {
        id: "collected.test",
        canonicalName: "COLLECTED.TEST",
        category: "test",
        parameters: [{ kind: "approx-number" }],
      },
      (args, ctx, evaluate) => {
        if (args.length < 2) return new SpreadsheetError(ErrorType.VALUE);

        const collected = evaluate(args[0], ctx);
        if (!isArrayValue(collected)) {
          return new SpreadsheetError(ErrorType.VALUE);
        }

        const sum = collected.values.flat().reduce((total, value) => (
          total + (unwrapCellValue(value) as number)
        ), 0);
        return { collected: sum, liftedArgs: [args[1]] };
      },
      (sum, [factor], ctx) => ctx.numeric.fromNumber(sum * (factor as number)),
    );

    const values = new Map<ASTNode, FormulaResult>([
      [valuesNode, valuesArray],
      [factorNode, factorArray],
    ]);
    const result = definition.impl(
      [valuesNode, factorNode],
      makeContext(),
      (node) => values.get(node) ?? null,
    );

    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected an array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[60], [120]]);
  });

  it("supports branch-aware lifting over already-evaluated results", () => {
    const condition = createArrayValue({
      height: 2,
      width: 1,
      values: [[true], [false]],
    });
    const whenTrue = createArrayValue({
      height: 2,
      width: 1,
      values: [[numeric(1)], [new SpreadsheetError(ErrorType.NA)]],
    });
    const whenFalse = createArrayValue({
      height: 2,
      width: 1,
      values: [[new SpreadsheetError(ErrorType.DIV0)], [numeric(2)]],
    });

    const result = liftFormulaResults(
      [condition, whenTrue, whenFalse],
      ([conditionCell, trueCell, falseCell]) => (
        conditionCell ? trueCell : falseCell
      ),
      { propagateErrors: false },
    );

    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected an array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[1], [2]]);
  });
});
