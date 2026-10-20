import type { ASTNode } from "./ast";
import type { EvalContext } from "./eval-context";
import type { FormulaEvaluationResult, FormulaResult } from "./reference-value";

export type FormulaFunctionParameterKind =
  | "scalar"
  | "numeric"
  | "approx-number"
  | "strict-approx-number"
  | "count"
  | "truncated"
  | "non-negative-truncated";

type DeepReadonlyFormulaData<Value> = Value extends (...args: never[]) => unknown
  ? Value
  : Value extends readonly (infer Entry)[]
    ? readonly DeepReadonlyFormulaData<Entry>[]
    : Value extends object
      ? { readonly [Key in keyof Value]: DeepReadonlyFormulaData<Value[Key]> }
      : Value;

export type FormulaFunctionDefaultValue =
  | DeepReadonlyFormulaData<FormulaResult>
  | number;

export interface FormulaFunctionParameter {
  readonly kind?: FormulaFunctionParameterKind;
  readonly optional?: boolean;
  readonly defaultValue?: FormulaFunctionDefaultValue;
  readonly signatureId?: string;
}

export type FormulaFunctionSignatureOptionAnnotation =
  | "ignore_hidden_rows";

export interface FormulaFunctionSignatureParameterOption {
  readonly value: string;
  readonly label?: string;
  readonly functionId?: string;
  readonly annotation?: FormulaFunctionSignatureOptionAnnotation;
}

export interface FormulaFunctionSignatureParameter {
  readonly id: string;
  readonly optional?: boolean;
  readonly options?: readonly FormulaFunctionSignatureParameterOption[];
}

export interface FormulaFunctionSignature {
  readonly parameters: readonly FormulaFunctionSignatureParameter[];
  readonly repeatableParameterStart?: number;
  readonly allowOmittedArguments?: boolean;
}

export type FormulaFunctionImplementation = (
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
) => FormulaResult;

export type FormulaResultEvaluator = (node: ASTNode, ctx: EvalContext) => FormulaEvaluationResult;
export type FormulaResultImplementation = (args: ASTNode[], ctx: EvalContext,
  evaluate: FormulaResultEvaluator, reference?: FormulaResultEvaluator) => FormulaEvaluationResult;

/** An executable argument is evaluated only when its function asks for it. */
export interface FormulaCallArgument {
  readonly omitted: boolean;
  readonly evaluate: () => FormulaResult;
}

export type FormulaCompiledCallImplementation = (
  args: readonly FormulaCallArgument[],
  ctx: EvalContext,
) => FormulaResult;

export interface FormulaFunctionDefinition {
  readonly id: string;
  readonly canonicalName: string;
  readonly category: string;
  readonly volatile?: boolean;
  readonly parameters?: readonly FormulaFunctionParameter[];
  readonly signature?: FormulaFunctionSignature;
  readonly impl: FormulaFunctionImplementation;
  /** Reference-result intent is opt-in and owned by this implementation. */
  readonly referenceCall?: Readonly<{implementation: FormulaFunctionImplementation;
    execute: (args: ASTNode[], ctx: EvalContext, evaluate: FormulaResultEvaluator,
      reference: FormulaResultEvaluator) => FormulaEvaluationResult}>;
  /** Result presentation is valid only for the implementation that owns it. */
  readonly resultCall?: Readonly<{implementation:FormulaFunctionImplementation;execute:FormulaResultImplementation}>;
  /** Executable call semantics for the captured implementation. The registry
   * keeps this only when it belongs to the implementation being registered. */
  readonly compiledCall?: Readonly<{
    implementation: FormulaFunctionImplementation;
    execute: FormulaCompiledCallImplementation;
  }>;
}
