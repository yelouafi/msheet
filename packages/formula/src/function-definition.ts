import type { ASTNode } from "./ast";
import type { EvalContext } from "./eval-context";
import type { FormulaResult } from "./reference-value";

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
  signatureId?: string;
}

export type FormulaFunctionSignatureOptionAnnotation =
  | "ignore_hidden_rows";

export interface FormulaFunctionSignatureParameterOption {
  value: string;
  label?: string;
  functionId?: string;
  annotation?: FormulaFunctionSignatureOptionAnnotation;
}

export interface FormulaFunctionSignatureParameter {
  id: string;
  optional?: boolean;
  options?: readonly FormulaFunctionSignatureParameterOption[];
}

export interface FormulaFunctionSignature {
  parameters: readonly FormulaFunctionSignatureParameter[];
  repeatableParameterStart?: number;
  allowOmittedArguments?: boolean;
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
  parameters?: readonly FormulaFunctionParameter[];
  signature?: FormulaFunctionSignature;
  impl: FormulaFunctionImplementation;
}
