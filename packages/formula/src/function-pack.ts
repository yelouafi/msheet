import type {
  FormulaFunctionDefinition,
  FormulaFunctionSignature,
} from "./function-definition";
import type { FormulaFunctionLocaleBundle } from "./function-locale-bundle";

export interface FormulaFunctionPack {
  readonly name?: string;
  readonly functions?: readonly FormulaFunctionDefinition[];
  readonly localeBundles?: readonly FormulaFunctionLocaleBundle[];
  readonly signatures?: Readonly<Record<string, FormulaFunctionSignature>>;
}
