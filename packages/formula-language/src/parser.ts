import { parse as parseBase } from "@msheet/formula/parser";
import type { ASTNode } from "@msheet/formula/ast";
import type { Token } from "@msheet/formula/tokens";
import {
  resolveFormulaFunctionRegistry,
  type FormulaFunctionResolutionOptions,
} from "./function-registry";

export type { FormulaParserOptions } from "@msheet/formula/parser";

export function parse(
  tokens: Token[],
  options: FormulaFunctionResolutionOptions = {},
): ASTNode {
  return parseBase(tokens, {
    functionRegistry: resolveFormulaFunctionRegistry(options),
  });
}
