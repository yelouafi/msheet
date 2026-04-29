import type {
  FormulaFunctionDefinition,
  FormulaFunctionSignature,
  FormulaFunctionSignatureParameter,
} from "@msheet/formula/function-definition";
import { buildFormulaFunctionSignaturesFromDefinitions } from "@msheet/formula/function-signature-synthesis";
import { MATH_FUNCTIONS } from "./math";
import { MATH_SPECIAL_FUNCTIONS } from "./math-special";

function required(id: string): FormulaFunctionSignatureParameter {
  return { id };
}

function optional(id: string): FormulaFunctionSignatureParameter {
  return { id, optional: true };
}

function signature(
  parameters: readonly FormulaFunctionSignatureParameter[],
  repeatableParameterStart?: number,
): FormulaFunctionSignature {
  return repeatableParameterStart === undefined
    ? { parameters }
    : { parameters, repeatableParameterStart };
}

const EXPLICIT_MATH_FORMULA_FUNCTION_SIGNATURES: Readonly<Record<string, FormulaFunctionSignature>> = {
  "erf": signature([required("number1"), optional("number2")]),
  "gcd": signature([required("number1"), optional("number2")], 1),
  "lcm": signature([required("number1"), optional("number2")], 1),
  "multinomial": signature([required("number1"), optional("number2")], 1),
  "seriessum": signature([
    required("number1"),
    required("number2"),
    required("number3"),
    required("number4"),
  ]),
  "sumsq": signature([required("number1"), optional("number2")], 1),
};

function buildMathFormulaFunctionSignatures(
  definitions: readonly FormulaFunctionDefinition[],
): Readonly<Record<string, FormulaFunctionSignature>> {
  const generated = buildFormulaFunctionSignaturesFromDefinitions(definitions);

  return {
    ...generated,
    ...EXPLICIT_MATH_FORMULA_FUNCTION_SIGNATURES,
  };
}

export const MATH_FORMULA_FUNCTION_SIGNATURES = buildMathFormulaFunctionSignatures([
  ...MATH_FUNCTIONS,
  ...MATH_SPECIAL_FUNCTIONS,
]);
