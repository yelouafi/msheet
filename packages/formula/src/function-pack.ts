import type {
  FormulaFunctionDefinition,
  FormulaFunctionSignature,
} from "./function-definition";
import type { FormulaFunctionLocaleBundle } from "./function-locale-bundle";

export interface FormulaFunctionPack {
  name?: string;
  functions?: readonly FormulaFunctionDefinition[];
  localeBundles?: readonly FormulaFunctionLocaleBundle[];
  signatures?: Readonly<Record<string, FormulaFunctionSignature>>;
}
