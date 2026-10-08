import { prepareFormulaRewrite } from "./sheet-references";
import { rewriteStructuralFormulaReferences } from "./structural-formula-references";
import type { AxisSplice } from "../internal/axis-splice";
import type { CalculationBudget } from "../model/calculation-limits";

type FormulaStores = Pick<Parameters<typeof prepareFormulaRewrite>[0], "sheets" | "names" | "tables">;

/** Compose explicit formula-bearing stores using their authored host sheets.
 * Coordinates and range metadata are separate participants in the root edit. */
export function prepareStructuralFormulaOwners(stores: FormulaStores, targetSheetId: string,
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  const target = Object.hasOwn(stores.sheets, targetSheetId) ? stores.sheets[targetSheetId] : undefined;
  if (!target) throw new TypeError("Missing structural target worksheet.");
  return prepareFormulaRewrite({...stores, programs: {}, cellTraversal: "authored", budget, rewrite(formula, owner) {
    if (owner.definedName !== undefined && owner.sheetId === undefined) {
      // Workbook-scoped names resolve unqualified references on the caller's
      // sheet. A single rewritten definition cannot encode two projections.
      const external = rewriteStructuralFormulaReferences(formula, "", target.name, axis, splice, budget);
      const local = rewriteStructuralFormulaReferences(formula, target.name, target.name, axis, splice, budget);
      if (external !== local) throw new TypeError("Cannot structurally rewrite a caller-relative workbook name.");
      return external;
    }
    const host = owner.sheetId && Object.hasOwn(stores.sheets, owner.sheetId) ? stores.sheets[owner.sheetId] : undefined;
    if (!host) throw new TypeError("Missing formula owner worksheet.");
    return rewriteStructuralFormulaReferences(formula, host.name, target.name, axis, splice, budget);
  }});
}
