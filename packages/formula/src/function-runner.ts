import type { ASTNode } from "./ast";
import type { CellValue } from "@msheet/core/types";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import type { NumericValue } from "@msheet/core/numeric";
import {
  createLiftedArrayValue,
  getLiftedElement,
  resolveArrayLiftShape,
  type ArrayLiftPosition,
} from "./array-lifting";
import { coerceScalarToNumeric } from "./coercion";
import type { EvalContext } from "./eval-context";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionImplementation,
  FormulaCallArgument,
  FormulaFunctionParameter,
} from "./function-definition";
import type { FormulaResult } from "./reference-value";

type EvaluateFn = Parameters<FormulaFunctionImplementation>[2];

export type VectorizedFormulaFunctionArgument = CellValue | NumericValue | number;

export interface VectorizedFormulaFunctionOptions {
  parameters: readonly FormulaFunctionParameter[];
  implementation: (
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: EvalContext,
    position: ArrayLiftPosition,
  ) => CellValue;
  propagateErrors?: boolean;
}

export type VectorizedFormulaFunctionDefinition = Omit<
  FormulaFunctionDefinition,
  "impl" | "parameters" | "compiledCall"
> & {
  parameters?: readonly FormulaFunctionParameter[];
  propagateErrors?: boolean;
};

export interface CollectedVectorizedFormulaFunctionState<TCollected> {
  collected: TCollected;
  liftedArgs: readonly ASTNode[];
}

export interface LiftFormulaResultsOptions {
  resources?: EvalContext["resources"];
  propagateErrors?: boolean;
}

export function executeFormulaFunction(
  definition: FormulaFunctionDefinition,
  args: Parameters<FormulaFunctionImplementation>[0],
  ctx: Parameters<FormulaFunctionImplementation>[1],
  evaluate: EvaluateFn,
): FormulaResult {
  return definition.impl(args, ctx, evaluate);
}

/** The interpreter and executable compiler present the same lazy arguments. */
export function bindAstFormulaArguments(args: readonly ASTNode[], ctx: EvalContext, evaluate: EvaluateFn): FormulaCallArgument[] {
  return args.map(arg => ({omitted: arg.type === "omitted", evaluate: () => evaluate(arg, ctx)}));
}

function executeVectorizedFunction(
  options: VectorizedFormulaFunctionOptions,
  args: readonly FormulaCallArgument[],
  ctx: EvalContext,
): FormulaResult {
  const validatedArgs = resolveVectorizedArguments(options.parameters, args, ctx);
  if (isError(validatedArgs)) return validatedArgs;

  const mapCells = (
    scalarArgs: readonly CellValue[],
    position: ArrayLiftPosition,
  ): CellValue => {
    const coercedArgs = scalarArgs.map((value, index) => (
      coerceVectorizedArgument(value, options.parameters[index], ctx)
    ));
    const coercionError = coercedArgs.find((value, index): value is SpreadsheetError => {
      if (!isError(value)) return false;
      const kind = options.parameters[index]?.kind ?? "scalar";
      return !(options.propagateErrors === false && kind === "scalar");
    });
    if (coercionError) return coercionError;

    return options.implementation(
      coercedArgs as VectorizedFormulaFunctionArgument[],
      ctx,
      position,
    );
  };

  if (validatedArgs.length > 6) return new SpreadsheetError(ErrorType.VALUE);
  return liftFormulaResults(validatedArgs, mapCells, {
    propagateErrors: options.propagateErrors,
    resources: ctx.resources,
  });
}

export function createVectorizedFunctionImplementation(
  options: VectorizedFormulaFunctionOptions,
): FormulaFunctionImplementation {
  return (args, ctx, evaluate) => executeVectorizedFunction(options, bindAstFormulaArguments(args, ctx, evaluate), ctx);
}

export function liftFormulaResults(
  values: readonly FormulaResult[],
  mapCell: (
    values: readonly CellValue[],
    position: ArrayLiftPosition,
  ) => CellValue,
  options: LiftFormulaResultsOptions = {},
): FormulaResult {
  const shape = resolveArrayLiftShape(values);
  if (isError(shape)) return shape;

  if (shape === null) {
    if (options.propagateErrors !== false) {
      const error = values.find((value): value is SpreadsheetError => isError(value));
      if (error) return error;
    }
    return mapCell(values as readonly CellValue[], { rowIndex: 0, colIndex: 0 });
  }

  return createLiftedArrayValue(shape, (position) => {
    const scalarValues = values.map((value) => (
      getLiftedElement(value, position.rowIndex, position.colIndex)
    ));
    if (options.propagateErrors !== false) {
      const error = scalarValues.find((value): value is SpreadsheetError => isError(value));
      if (error) return error;
    }
    return mapCell(scalarValues, position);
  }, options.resources);
}

export function defineVectorizedFormulaFunction<Context extends EvalContext = EvalContext>(
  definition: VectorizedFormulaFunctionDefinition,
  implementation: (
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: Context,
  ) => CellValue,
  options: {readonly compiledCall?: boolean} = {},
): FormulaFunctionDefinition {
  const { parameters = [], propagateErrors, ...baseDefinition } = definition;
  const vectorized = {
    parameters,
    propagateErrors,
    implementation: (args: readonly VectorizedFormulaFunctionArgument[], ctx: EvalContext) => implementation(args, ctx as Context),
  };
  const impl = createVectorizedFunctionImplementation(vectorized);
  return {
    ...baseDefinition,
    parameters,
    impl,
    ...(options.compiledCall ? {compiledCall: {implementation: impl,
      execute: (args: readonly FormulaCallArgument[], ctx: EvalContext) => executeVectorizedFunction(vectorized, args, ctx)}} : {}),
  };
}

export function defineCollectedVectorizedFormulaFunction<
  TCollected,
  Context extends EvalContext = EvalContext,
>(
  definition: VectorizedFormulaFunctionDefinition & {
    parameters: readonly FormulaFunctionParameter[];
  },
  collect: (
    args: Parameters<FormulaFunctionImplementation>[0],
    ctx: Context,
    evaluate: EvaluateFn,
  ) => CollectedVectorizedFormulaFunctionState<TCollected> | SpreadsheetError,
  implementation: (
    collected: TCollected,
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: Context,
  ) => CellValue,
): FormulaFunctionDefinition {
  const { parameters, propagateErrors, ...baseDefinition } = definition;

  return {
    ...baseDefinition,
    parameters,
    impl(args, ctx, evaluate) {
      const collectedState = collect(args, ctx as Context, evaluate);
      if (isError(collectedState)) return collectedState;

      const vectorizedImpl = createVectorizedFunctionImplementation({
        parameters,
        propagateErrors,
        implementation: (scalarArgs, innerCtx) => implementation(
          collectedState.collected,
          scalarArgs,
          innerCtx as Context,
        ),
      });

      return vectorizedImpl([...collectedState.liftedArgs], ctx, evaluate);
    },
  };
}

function resolveVectorizedArguments(
  parameters: readonly FormulaFunctionParameter[],
  args: readonly FormulaCallArgument[],
  ctx: Parameters<FormulaFunctionImplementation>[1],
): FormulaResult[] | SpreadsheetError {
  const requiredCount = parameters.filter(
    (parameter) => !parameter.optional && parameter.defaultValue === undefined,
  ).length;

  if (args.length < requiredCount || args.length > parameters.length) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  return parameters.map((parameter, index) => {
    if (index < args.length) {
      if (args[index]?.omitted) {
        if (parameter.defaultValue !== undefined) {
          return typeof parameter.defaultValue === "number"
            ? ctx.numeric.fromNumber(parameter.defaultValue)
            : parameter.defaultValue as FormulaResult;
        }
        if (parameter.optional) {
          return null;
        }
      }
      return args[index].evaluate();
    }
    if (parameter.defaultValue !== undefined) {
      return typeof parameter.defaultValue === "number"
        ? ctx.numeric.fromNumber(parameter.defaultValue)
        : parameter.defaultValue as FormulaResult;
    }
    return null;
  });
}

function coerceVectorizedArgument(
  value: CellValue,
  parameter: FormulaFunctionParameter,
  ctx: EvalContext,
): VectorizedFormulaFunctionArgument | SpreadsheetError {
  const kind = parameter.kind ?? "scalar";
  if (kind === "scalar") return value;
  if (kind === "strict-approx-number") {
    if (typeof value === "boolean" || typeof value === "string") {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    const numeric = coerceScalarToNumeric(value, ctx.numeric);
    if (isError(numeric)) return numeric;
    return ctx.numeric.toApproxNumber(numeric);
  }

  const numeric = coerceScalarToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;

  switch (kind) {
    case "numeric":
      return numeric;
    case "approx-number":
      return ctx.numeric.toApproxNumber(numeric);
    case "count":
      return Math.trunc(ctx.numeric.toApproxNumber(numeric));
    case "truncated":
    {
      const approxValue = ctx.numeric.toApproxNumber(numeric);
      return Math.trunc(approxValue);
    }
    case "non-negative-truncated":
    {
      const approxValue = ctx.numeric.toApproxNumber(numeric);
      if (approxValue < 0) return new SpreadsheetError(ErrorType.NUM);
      return Math.trunc(approxValue);
    }
    default:
      return value;
  }
}
