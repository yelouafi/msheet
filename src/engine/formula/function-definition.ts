import type { ASTNode } from "./ast";
import type { CellValue } from "../core/types";
import type { EvalContext } from "./evaluator";

export type SupportedFormulaLocale = "en" | "fr";

export type FormulaFunctionImplementation = (
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => CellValue,
) => CellValue;

export interface FormulaFunctionDefinition {
  id: string;
  canonicalName: string;
  category: string;
  volatile?: boolean;
  aliases?: readonly string[];
  localizedNames?: Partial<Record<SupportedFormulaLocale, readonly string[]>>;
  impl: FormulaFunctionImplementation;
}
