import type { StructuralFormulaBinding } from "./rule-formula-binding";

/** A name is one semantic owner with independent historical caller coordinates
 * on each sheet. Programs retain their own original reference-resolution host. */
export interface NameFormulaBinding {
  readonly callerSheetId: string;
  readonly bindings: readonly StructuralFormulaBinding[];
}
