import type { ASTNode } from "./ast";
import type { EvalContext } from "./evaluator";
import type { FormulaResult } from "./reference-value";

export type SupportedFormulaLocale = "en" | "fr";
export type FormulaFunctionParameterKind =
  | "scalar"
  | "numeric"
  | "approx-number"
  | "strict-approx-number"
  | "count"
  | "truncated"
  | "non-negative-truncated";
export type FormulaFunctionDefaultValue = FormulaResult | number;

export interface FormulaFunctionParameter {
  kind?: FormulaFunctionParameterKind;
  optional?: boolean;
  defaultValue?: FormulaFunctionDefaultValue;
}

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
  parameters?: readonly FormulaFunctionParameter[];
  impl: FormulaFunctionImplementation;
}
