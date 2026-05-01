import type { FormulaFunctionDefinition } from "../../function-definition";
import type { FormulaFunctionPack } from "../../function-pack";
import { createFormulaFunctionRegistry } from "../../function-registry";

function noopDefinition(
  id: string,
  canonicalName: string,
): FormulaFunctionDefinition {
  return {
    id,
    canonicalName,
    category: "test",
    impl: () => null,
  };
}

const TEST_FUNCTIONS: readonly FormulaFunctionDefinition[] = [
  noopDefinition("average", "AVERAGE"),
  noopDefinition("choose", "CHOOSE"),
  noopDefinition("dcount", "DCOUNT"),
  noopDefinition("drop", "DROP"),
  noopDefinition("growth", "GROWTH"),
  noopDefinition("if", "IF"),
  noopDefinition("lambda", "LAMBDA"),
  noopDefinition("linest", "LINEST"),
  noopDefinition("log10", "LOG10"),
  noopDefinition("logest", "LOGEST"),
  noopDefinition("reduce", "REDUCE"),
  noopDefinition("scan", "SCAN"),
  noopDefinition("sequence", "SEQUENCE"),
  noopDefinition("sum", "SUM"),
  noopDefinition("take", "TAKE"),
  noopDefinition("textsplit", "TEXTSPLIT"),
  noopDefinition("tocol", "TOCOL"),
  noopDefinition("torow", "TOROW"),
  noopDefinition("trend", "TREND"),
  noopDefinition("true", "TRUE"),
  noopDefinition("unique", "UNIQUE"),
  noopDefinition("xlookup", "XLOOKUP"),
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
