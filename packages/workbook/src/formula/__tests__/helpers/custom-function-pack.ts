import { isError } from "@msheet/core/errors";
import { coerceToNumeric } from "@msheet/formula/coercion";
import type { FormulaFunctionDefinition } from "@msheet/formula/function-definition";
import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { createFormulaFunctionRegistry } from "@msheet/formula-language";

const TEST_DOUBLEUP_FUNCTION: FormulaFunctionDefinition = {
  id: "doubleup",
  canonicalName: "DOUBLEUP",
  category: "test",
  parameters: [{ kind: "numeric" }],
  signature: {
    parameters: [{ id: "value" }],
  },
  impl(args, ctx, evaluate) {
    const valueNode = args[0];
    if (!valueNode) {
      return ctx.numeric.fromNumber(0);
    }

    const value = evaluate(valueNode, ctx);
    if (isError(value)) return value;

    const numericValue = coerceToNumeric(value, ctx.numeric);
    if (isError(numericValue)) return numericValue;

    return ctx.numeric.mul(numericValue, ctx.numeric.fromNumber(2));
  },
};

export const TEST_DOUBLEUP_FUNCTION_PACK: FormulaFunctionPack = {
  name: "test-doubleup",
  functions: [TEST_DOUBLEUP_FUNCTION],
  localeBundles: [
    {
      locale: "fr",
      functions: {
        doubleup: {
          displayName: "DOUBLEPLUS",
          parseNames: ["DOUBLEX"],
          parameters: {
            value: "valeur",
          },
        },
      },
    },
  ],
};

export const TEST_DOUBLEUP_FUNCTION_REGISTRY = createFormulaFunctionRegistry([
  TEST_DOUBLEUP_FUNCTION_PACK,
], { includeDefaultPacks: false });
