import type { ASTNode } from "./ast";
import { ErrorType, SpreadsheetError } from "../core/errors";
import type { EvalContext } from "./evaluator";
import type { FormulaResult } from "./reference-value";

export interface FormulaLambdaDefinition {
  params: string[];
  body: ASTNode;
}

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

export function invokeLambda(
  definition: FormulaLambdaDefinition,
  args: FormulaResult[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  if (definition.params.length !== args.length) {
    return new SpreadsheetError(ErrorType.VALUE, "Incorrect Parameters");
  }

  const names = { ...(ctx.names ?? {}) };
  for (let index = 0; index < definition.params.length; index += 1) {
    names[definition.params[index]!] = args[index]!;
  }

  return evaluate(definition.body, {
    ...ctx,
    names,
  });
}
