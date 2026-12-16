import type { Immutable } from "../internal/owned-data";
import type { ASTNode, StructuredReferenceNode } from "@msheet/formula/ast";

export type FormulaProgram =
  | { readonly kind: "compiled"; readonly ast: ASTNode; readonly cancelsAtRoot: boolean; readonly canEvaluateOwnedAst: boolean; readonly references: readonly FormulaReference[]; readonly names: readonly FormulaNameReference[]; readonly structuredReferences: readonly Immutable<StructuredReferenceNode>[] }
  | { readonly kind: "invalid"; readonly message: string };

export interface FormulaReference {
  readonly sheet: string | null;
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

export interface FormulaNameReference { readonly name: string; readonly qualifier?: string }
