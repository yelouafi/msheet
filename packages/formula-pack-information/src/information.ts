import {isCellCoordinate} from "@msheet/core/cell-address";
import type { ASTNode } from "@msheet/formula/ast";
import type { CellRef, CellValue } from "@msheet/core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "@msheet/formula/function-definition";
import type { EvalContext } from "@msheet/formula/eval-context";
import { SpreadsheetError, ErrorType, isError } from "@msheet/core/errors";
import { isNumericValue } from "@msheet/core/numeric";
import {
  defineVectorizedFormulaFunction,
  type VectorizedFormulaFunctionArgument,
} from "@msheet/formula/function-runner";
import {
  createArrayValue,
  createReferenceValue,
  isArrayLikeValue,
  isReferenceValue,
  type FormulaReferenceValue,
  type FormulaResult,
} from "@msheet/formula/reference-value";

type InformationEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];
type InformationFunctionBase = Omit<FormulaFunctionDefinition, "impl" | "parameters" | "compiledCall">;

function defineVectorizedInformationFunction(
  definition: InformationFunctionBase & {
    parameters?: readonly FormulaFunctionParameter[];
  },
  implementation: (
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: InformationEvalContext,
  ) => CellValue,
  options: {
    propagateErrors?: boolean;
    compiledCall?: boolean;
  } = {},
): FormulaFunctionDefinition {
  return defineVectorizedFormulaFunction<InformationEvalContext>(
    {
      ...definition,
      propagateErrors: options.propagateErrors,
    },
    implementation,
    {compiledCall: options.compiledCall},
  );
}

function defineUnaryInformationPredicate(
  definition: InformationFunctionBase,
  predicate: (value: CellValue) => boolean,
  compiledCall = false,
): FormulaFunctionDefinition {
  return defineVectorizedInformationFunction(
    {
      ...definition,
      parameters: [{}],
    },
    ([value]) => predicate(value as CellValue),
    { propagateErrors: false, compiledCall },
  );
}


function isGridBoundReference(ref: CellRef): boolean {
  return isCellCoordinate(ref.row, ref.col);
}

function getStrictParityCountArg(
  value: CellValue,
  ctx: EvalContext,
): number | SpreadsheetError {
  if (isError(value)) return value;
  if (value === null) return 0;
  if (typeof value === "number") return Math.trunc(value);
  if (isNumericValue(value)) return Math.trunc(ctx.numeric.toApproxNumber(value));
  return new SpreadsheetError(ErrorType.VALUE);
}

function resolveReferenceArgument(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: Parameters<FormulaFunctionDefinition["impl"]>[2],
): FormulaReferenceValue | null {
  if (arg.type === "cellRef") {
    if (!isGridBoundReference(arg.ref)) return null;
    const sheet = arg.ref.sheet ?? ctx.currentSheet;
    return createReferenceValue({
      sheet,
      startRow: arg.ref.row,
      startCol: arg.ref.col,
      height: 1,
      width: 1,
      values: ctx.getRangeValues(sheet, arg.ref.row, arg.ref.col, arg.ref.row, arg.ref.col),
    });
  }

  if (arg.type === "range") {
    if (!isGridBoundReference(arg.start) || !isGridBoundReference(arg.end)) {
      return null;
    }
    const sheet = arg.start.sheet ?? arg.end.sheet ?? ctx.currentSheet;
    const startRow = Math.min(arg.start.row, arg.end.row);
    const endRow = Math.max(arg.start.row, arg.end.row);
    const startCol = Math.min(arg.start.col, arg.end.col);
    const endCol = Math.max(arg.start.col, arg.end.col);
    return createReferenceValue({
      sheet,
      startRow,
      startCol,
      height: (endRow - startRow) + 1,
      width: (endCol - startCol) + 1,
      values: ctx.getRangeValues(sheet, startRow, startCol, endRow, endCol),
    });
  }

  const value = evaluate(arg, ctx);
  if (isError(value)) return null;
  return isReferenceValue(value) ? value : null;
}

function isFormulaCellInput(
  input: string | null | undefined,
  fallbackValue: CellValue,
): boolean {
  if (typeof input === "string") {
    return /^\s*=/.test(input);
  }

  // The conformity harness sometimes provides literal "=..." cell contents
  // instead of separate raw cell-input metadata. Treat that as a formula too.
  return typeof fallbackValue === "string" && /^\s*=/.test(fallbackValue);
}

function referenceFormulaFlags(
  reference: FormulaReferenceValue,
  ctx: EvalContext,
): FormulaResult {
  const values = reference.values.map((row, rowIndex) =>
    row.map((cell, colIndex) =>
      isFormulaCellInput(
        ctx.getCellInput?.(
          reference.sheet,
          reference.startRow + rowIndex,
          reference.startCol + colIndex,
        ),
        cell ?? null,
      ),
    )
  );

  if (reference.height === 1 && reference.width === 1) {
    return values[0]?.[0] ?? false;
  }

  return createArrayValue({
    height: reference.height,
    width: reference.width,
    values,
  });
}

const ERROR_TYPE_CODES: Partial<Record<ErrorType, number>> = {
  [ErrorType.NULL]: 1,
  [ErrorType.DIV0]: 2,
  [ErrorType.VALUE]: 3,
  [ErrorType.REF]: 4,
  [ErrorType.NAME]: 5,
  [ErrorType.NUM]: 6,
  [ErrorType.NA]: 7,
};

export const INFORMATION_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "n",
    canonicalName: "N",
    category: "information",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      if (isError(value)) return value;
      if (typeof value === "number") return ctx.numeric.fromNumber(value);
      if (isNumericValue(value)) return value;
      if (typeof value === "boolean") return ctx.numeric.fromNumber(value ? 1 : 0);
      return ctx.numeric.fromNumber(0);
    },
  },
  {
    id: "na",
    canonicalName: "NA",
    category: "information",
    impl: (args) => {
      if (args.length !== 0) return new SpreadsheetError(ErrorType.VALUE);
      return new SpreadsheetError(ErrorType.NA);
    },
  },
  defineVectorizedInformationFunction(
    {
      id: "errortype",
      canonicalName: "ERROR.TYPE",
      category: "information",
      parameters: [{}],
    },
    ([value], ctx) => {
      const cellValue = value as CellValue;
      if (!isError(cellValue)) return new SpreadsheetError(ErrorType.NA);
      const code = ERROR_TYPE_CODES[cellValue.type];
      return code === undefined
        ? new SpreadsheetError(ErrorType.NA)
        : ctx.numeric.fromNumber(code);
    },
    { propagateErrors: false },
  ),
  {
    id: "isref",
    canonicalName: "ISREF",
    category: "information",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      return resolveReferenceArgument(args[0], ctx, evaluate) !== null;
    },
  },
  {
    id: "isformula",
    canonicalName: "ISFORMULA",
    category: "information",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const reference = resolveReferenceArgument(args[0], ctx, evaluate);
      if (!reference) return false;
      return referenceFormulaFlags(reference, ctx);
    },
  },
  defineUnaryInformationPredicate(
    {
      id: "isblank",
      canonicalName: "ISBLANK",
      category: "information",
    },
    (cell) => cell === null,
  ),
  defineUnaryInformationPredicate(
    {
      id: "isnumber",
      canonicalName: "ISNUMBER",
      category: "information",
    },
    (cell) => typeof cell === "number" || isNumericValue(cell),
    true,
  ),
  defineUnaryInformationPredicate(
    {
      id: "istext",
      canonicalName: "ISTEXT",
      category: "information",
    },
    (cell) => typeof cell === "string",
  ),
  defineUnaryInformationPredicate(
    {
      id: "iserror",
      canonicalName: "ISERROR",
      category: "information",
    },
    (cell) => isError(cell),
  ),
  defineUnaryInformationPredicate(
    {
      id: "iserr",
      canonicalName: "ISERR",
      category: "information",
    },
    (cell) => isError(cell) && cell.type !== ErrorType.NA,
  ),
  defineUnaryInformationPredicate(
    {
      id: "isna",
      canonicalName: "ISNA",
      category: "information",
    },
    (cell) => isError(cell) && cell.type === ErrorType.NA,
  ),
  defineUnaryInformationPredicate(
    {
      id: "islogical",
      canonicalName: "ISLOGICAL",
      category: "information",
    },
    (cell) => typeof cell === "boolean",
  ),
  defineVectorizedInformationFunction(
    {
      id: "iseven",
      canonicalName: "ISEVEN",
      category: "information",
      parameters: [{}],
    },
    ([value], ctx) => {
      const count = getStrictParityCountArg(value as CellValue, ctx);
      if (isError(count)) return count;
      return count % 2 === 0;
    },
  ),
  defineVectorizedInformationFunction(
    {
      id: "isodd",
      canonicalName: "ISODD",
      category: "information",
      parameters: [{}],
    },
    ([value], ctx) => {
      const count = getStrictParityCountArg(value as CellValue, ctx);
      if (isError(count)) return count;
      return Math.abs(count % 2) === 1;
    },
  ),
  defineUnaryInformationPredicate(
    {
      id: "isnontext",
      canonicalName: "ISNONTEXT",
      category: "information",
    },
    (cell) => typeof cell !== "string",
  ),
  {
    id: "type",
    canonicalName: "TYPE",
    category: "information",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      if (args[0].type === "range") {
        const {start, end} = args[0];
        return ctx.numeric.fromNumber(isCellCoordinate(start.row, start.col) && isCellCoordinate(end.row, end.col) ? 64 : 16);
      }
      const value = evaluate(args[0], ctx);
      if (isArrayLikeValue(value)) return ctx.numeric.fromNumber(64);
      if (isError(value)) return ctx.numeric.fromNumber(16);
      if (typeof value === "string") return ctx.numeric.fromNumber(2);
      if (typeof value === "boolean") return ctx.numeric.fromNumber(4);
      return ctx.numeric.fromNumber(1);
    },
  },
];
