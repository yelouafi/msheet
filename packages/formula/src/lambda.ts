import type { ASTNode } from "./ast";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import type { EvalContext } from "./eval-context";
import type { FormulaResult } from "./reference-value";

export interface FormulaLambdaDefinition {
  params: string[];
  body: ASTNode;
}

export type FormulaLambdaInvoker = (args: readonly FormulaResult[]) => FormulaResult;

function normalizeLambdaParamName(name: string): string {
  return name.trim().toUpperCase();
}

export function extractLambdaDefinition(
  node: ASTNode,
): FormulaLambdaDefinition | SpreadsheetError | null {
  if (node.type !== "functionCall" || node.functionId !== "lambda") {
    return null;
  }

  if (node.args.length < 1) {
    return new SpreadsheetError(ErrorType.VALUE, "Incorrect Parameters");
  }

  const params: string[] = [];
  const seen = new Set<string>();

  for (const arg of node.args.slice(0, -1)) {
    if (arg.type !== "name") {
      return new SpreadsheetError(ErrorType.VALUE, "Incorrect Parameters");
    }

    const normalized = normalizeLambdaParamName(arg.name);
    if (!normalized || normalized.includes(".") || seen.has(normalized)) {
      return new SpreadsheetError(ErrorType.VALUE, "Incorrect Parameters");
    }

    seen.add(normalized);
    params.push(normalized);
  }

  return {
    params,
    body: node.args[node.args.length - 1]!,
  };
}

export function invokeLambda<Result = FormulaResult>(
  definition: FormulaLambdaDefinition,
  args: FormulaResult[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => Result,
): Result | SpreadsheetError {
  return createLambdaInvoker(definition, ctx, evaluate)(args);
}

function assignLambdaArgs(
  definition: FormulaLambdaDefinition,
  args: readonly FormulaResult[],
  names: Record<string, FormulaResult>,
): SpreadsheetError | null {
  if (definition.params.length !== args.length) {
    return new SpreadsheetError(ErrorType.VALUE, "Incorrect Parameters");
  }

  for (let index = 0; index < definition.params.length; index += 1) {
    // Own the parameter even when a parent LET exposes a read-only lazy name.
    Object.defineProperty(names, definition.params[index]!, {
      value: args[index]!, writable: true, enumerable: true, configurable: true,
    });
  }

  return null;
}

export function createLambdaInvoker<Result = FormulaResult>(
  definition: FormulaLambdaDefinition,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => Result,
): (args: readonly FormulaResult[]) => Result | SpreadsheetError {
  const lambdaCtx = Object.create(ctx) as EvalContext;
  const names = Object.create(ctx.names ?? null) as Record<string, FormulaResult>;
  lambdaCtx.names = names;
  lambdaCtx.resultNames = Object.create(ctx.resultNames ?? null);
  for (const param of definition.params) Object.defineProperty(lambdaCtx.resultNames, param, {value:undefined});
  const parameters = new Set(definition.params.map(normalizeLambdaParamName));
  lambdaCtx.resolveDefinedNameExpression = (name, qualifier) => {
    // Scalar parameters also shadow outer callable names, including aliases.
    if (!qualifier && parameters.has(normalizeLambdaParamName(name))) {
      return {node: {type: "name", name, span: definition.body.span}, context: lambdaCtx};
    }
    return ctx.resolveDefinedNameExpression?.(name, qualifier);
  };

  return (args) => {
    const assignmentError = assignLambdaArgs(definition, args, names);
    if (assignmentError) return assignmentError;
    return evaluate(definition.body, lambdaCtx);
  };
}
