import type {FormulaFunctionImplementation} from "@msheet/formula/function-definition";
import type {EvalContext} from "@msheet/formula/eval-context";
import {formulaValue, formulaResult, type FormulaEvaluationResult, type FormulaResult} from "@msheet/formula/reference-value";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import {resolveReferenceData} from "@msheet/formula/grid-runtime";

export const evaluateLet: FormulaFunctionImplementation = (args,ctx,evaluate) => formulaValue(
  evaluateLetResult(args,ctx,(node,local)=>formulaResult(evaluate(node,local))));

export const evaluateLetResult: import("@msheet/formula/function-definition").FormulaResultImplementation = (args,ctx,evaluate,reference) => formulaResult(evaluateBindings(args,ctx,evaluate,reference ?? ((node,context) => {
  if (node.type !== "cellRef") return evaluate(node,context);
  context.resources?.step?.();
  return formulaResult(resolveReferenceData(node,context));
})));

function evaluateBindings(args: Parameters<FormulaFunctionImplementation>[0],ctx: EvalContext,
  evaluate: (node: typeof args[number],context:EvalContext)=>FormulaEvaluationResult,
  reference: typeof evaluate): FormulaResult | FormulaEvaluationResult {
  if (args.length < 3 || args.length > 253 || args.length % 2 !== 1) {
    return new SpreadsheetError(ErrorType.VALUE, "LET requires name/value pairs and a result");
  }
  const declared = new Set<string>();
  for (let index = 0; index < args.length - 1; index += 2) {
    const label = args[index]!;
    // Excel 16.114 UI (2026-10-19): 249 characters accepted, 250 rejected.
    if (label.type !== "name" || label.qualifier || label.name.length > 249
      || !/^[\p{L}_\\][\p{L}\p{N}_]*$/u.test(label.name)
      || declared.has(label.name.toUpperCase())) {
      return new SpreadsheetError(ErrorType.VALUE, "Invalid LET name");
    }
    declared.add(label.name.toUpperCase());
  }
  let local = ctx;
  const value = (node: typeof args[number], context: EvalContext, evaluator = evaluate) => {
    if (node.type === "omitted") return context.numeric.fromNumber(0);
    if (node.type === "cellRef") {
      return reference(node, context);
    }
    return evaluator(node, context);
  };
  for (let index = 0; index < args.length - 1; index += 2) {
    const label = args[index]!;
    if (label.type !== "name") throw new Error("Invalid LET declaration");
    const preceding = local, expression = args[index + 1]!;
    const names = Object.create(preceding.names ?? null) as Record<string, FormulaResult>;
    let evaluated = false, result: FormulaEvaluationResult;
    // Excel's unused self-reference returns 42: LET(x,A1,42) in A1. Defer
    // evaluation until use, cache even errors/blanks, and capture only prior names.
    const read = () => {
      if (!evaluated) {result = formulaResult(value(expression, preceding, reference)); evaluated = true;}
      return result;
    };
    Object.defineProperty(names, label.name.toUpperCase(), {get: () => formulaValue(read())});
    const resultNames=Object.create(preceding.resultNames ?? null) as Record<string,FormulaEvaluationResult>;
    Object.defineProperty(resultNames,label.name.toUpperCase(),{get:read});
    local = Object.create(preceding) as EvalContext;
    local.names = names;
    local.resultNames = resultNames;
    let expressionResolved = false;
    let callable: ReturnType<NonNullable<EvalContext["resolveDefinedNameExpression"]>>;
    local.resolveDefinedNameExpression = (name, qualifier) => {
      if (qualifier || name.trim().toUpperCase() !== label.name.toUpperCase()) {
        return preceding.resolveDefinedNameExpression?.(name, qualifier);
      }
      if (!expressionResolved) {
        preceding.resources?.step?.();
        callable = expression.type === "name"
          ? preceding.resolveDefinedNameExpression?.(expression.name, expression.qualifier) : undefined;
        callable ??= {node: expression, context: preceding};
        expressionResolved = true;
      }
      return callable;
    };
  }
  return value(args[args.length - 1]!, local);
}
