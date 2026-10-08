import {expect, it} from "vitest";
import {tokenize} from "../../tokenizer";
import {parse} from "../../parser";
import {createFormulaFunctionRegistry} from "../../function-registry";
const registry = createFormulaFunctionRegistry([]);

it("retains complete quoted identifier spans with escaped apostrophes", () => {
  for (const expression of ["'A1048577'", "'VRAI'", "'O''Brien'", "'Input Data'!'A1048577'"]) {
    const ast = parse(tokenize(expression), {functionRegistry: registry});
    expect(ast.type).toBe("name");
    expect(ast.span).toEqual({start: 0, end: expression.length});
  }
});

it("retains a quoted callee's exact source extent separately from its call", () => {
  const expression = "'O''Brien'(2)", ast = parse(tokenize(expression), {functionRegistry: registry});
  expect(ast.type).toBe("call");
  if (ast.type !== "call") throw new Error("Expected named call");
  expect(ast.callee.span).toEqual({start: 0, end: 10});
  expect(ast.span).toEqual({start: 0, end: expression.length});
});
