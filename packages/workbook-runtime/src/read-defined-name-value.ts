import type {CellCoord} from "@msheet/core/types";
import {ErrorType} from "@msheet/core/errors";
import {getFormulaExpression, parse, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {tokenize} from "@msheet/formula/tokenizer";
import {isArrayLikeValue, isMultiAreaReferenceValue} from "@msheet/formula/reference-value";
import {createCandidateValidationFormulaReader} from "./create-candidate-validation-formula-reader";
import {ownData, type Immutable} from "./internal/owned-data";
import type {CalculationBudget, CalculationLimits} from "./model/calculation-limits";
import type {StoredValue} from "./model/value";
import {storeFormulaScalarValue} from "./model/formula-value";
import type {WorkbookState} from "./model/workbook";

export type WorkbookDefinedNameValue =
  | {readonly kind: "scalar"; readonly value: Immutable<StoredValue>}
  | {readonly kind: "collection" | "function"};

const invalidResult = ownData({kind: "scalar" as const, value: {kind: "error" as const, type: ErrorType.VALUE}});

/** Evaluate one exact stored definition at a caller, without publishing cells
 * or exposing the evaluator's references and mutable domain objects. */
export function readDefinedNameValue(state: Immutable<WorkbookState>, key: string,
  sheetId: string, cell: Readonly<CellCoord>, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, budget: CalculationBudget): WorkbookDefinedNameValue | null {
  if (typeof key !== "string") throw new TypeError("Expected a defined-name identity.");
  if (!Object.hasOwn(state.document.namedRanges, key)) return null;
  const definition = state.document.namedRanges[key];
  if (definition.refersTo && !definition.referenceError) {
    budget.charge("maxExpressionSteps", definition.refersTo.length);
    const expression = getFormulaExpression(definition.refersTo);
    if (expression !== null) {
      const ast = parse(tokenize(expression, {decimalSeparator: "."}), {functionRegistry: registry});
      if (ast.type === "functionCall" && ast.functionId === "lambda") return ownData({kind: "function"});
    }
  }
  const reader = createCandidateValidationFormulaReader(state, registry, limits, budget);
  const value = reader.evaluateDefinedName(key, sheetId, cell);
  // The exact definition was found above; undefined is a malformed host
  // result here, not the missing-name sentinel used by the lower-level reader.
  if (value === undefined) return invalidResult;
  if (isArrayLikeValue(value)) {
    if (!Number.isSafeInteger(value.height) || value.height < 1 || !Number.isSafeInteger(value.width) || value.width < 1)
      return invalidResult;
    if (isMultiAreaReferenceValue(value) || value.height !== 1 || value.width !== 1)
      return ownData({kind: "collection"});
    const row = value.values[0];
    if (row !== undefined && !Array.isArray(row)) return invalidResult;
    return ownData({kind: "scalar", value: storeFormulaScalarValue(row?.[0] ?? null)});
  }
  return ownData({kind: "scalar", value: storeFormulaScalarValue(value)});
}
