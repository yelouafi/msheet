import type { ASTNode } from "./ast";
import type { EvalContext } from "./evaluator";
import type { FormulaResult } from "./reference-value";

export type SupportedFormulaLocale = "en" | "fr";

export type FormulaFunctionImplementation = (
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
) => FormulaResult;

export interface FormulaFunctionDefinition {
  id: string;
  canonicalName: string;
  category: string;
  volatile?: boolean;
  aliases?: readonly string[];
  localizedNames?: Partial<Record<SupportedFormulaLocale, readonly string[]>>;
  impl: FormulaFunctionImplementation;
}
