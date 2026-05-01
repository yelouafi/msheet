import type { FormulaFunctionDefinition } from "../../function-definition";
import type { FormulaFunctionPack } from "../../function-pack";
import { createFormulaFunctionRegistry } from "../../function-registry";

function noopDefinition(
  id: string,
  canonicalName: string,
  allowOmittedArguments = false,
): FormulaFunctionDefinition {
  return {
    id,
    canonicalName,
    category: "test",
    signature: {
      parameters: [],
      allowOmittedArguments,
    },
    impl: () => null,
  };
}

function noopOmittableDefinition(
  id: string,
  canonicalName: string,
): FormulaFunctionDefinition {
  return noopDefinition(id, canonicalName, true);
}

const TEST_FUNCTIONS: readonly FormulaFunctionDefinition[] = [
  noopDefinition("average", "AVERAGE"),
  noopDefinition("choose", "CHOOSE"),
  noopOmittableDefinition("dcount", "DCOUNT"),
  noopOmittableDefinition("dcounta", "DCOUNTA"),
  noopOmittableDefinition("drop", "DROP"),
  noopOmittableDefinition("growth", "GROWTH"),
  noopDefinition("if", "IF"),
  noopDefinition("lambda", "LAMBDA"),
  noopOmittableDefinition("linest", "LINEST"),
  noopDefinition("log10", "LOG10"),
  noopOmittableDefinition("logest", "LOGEST"),
  noopOmittableDefinition("reduce", "REDUCE"),
  noopOmittableDefinition("scan", "SCAN"),
  noopOmittableDefinition("sequence", "SEQUENCE"),
  noopDefinition("sum", "SUM"),
  noopOmittableDefinition("take", "TAKE"),
  noopOmittableDefinition("textsplit", "TEXTSPLIT"),
  noopOmittableDefinition("tocol", "TOCOL"),
  noopOmittableDefinition("torow", "TOROW"),
  noopOmittableDefinition("trend", "TREND"),
  noopDefinition("true", "TRUE"),
  noopOmittableDefinition("unique", "UNIQUE"),
  noopOmittableDefinition("xlookup", "XLOOKUP"),
];

export const TEST_FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "test-formula-parser-functions",
  functions: TEST_FUNCTIONS,
  localeBundles: [
    {
      locale: "fr",
      functions: {
        sum: {
          displayName: "SOMME",
        },
      },
    },
  ],
};

export const TEST_FORMULA_FUNCTION_REGISTRY = createFormulaFunctionRegistry([
  TEST_FORMULA_FUNCTION_PACK,
]);
