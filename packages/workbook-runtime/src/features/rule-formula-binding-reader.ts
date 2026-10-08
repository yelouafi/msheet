import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { CellCoord } from "@msheet/core/types";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readStructuralFormulaBinding, type StructuralFormulaBinding } from "./structural-formula-bindings";

export interface RuleFormulaBindingEntry {
  readonly sheetId: string;
  readonly ruleId: string;
  /** Formula slot identity retained by the rule; each program owns its basis. */
  readonly formula: string;
  readonly bindings: readonly Immutable<StructuralFormulaBinding>[];
}

/** One snapshot's formula-only read capability. Document composition validates
 * complete coverage before constructing this index; this reader rejects a
 * missing or ambiguous destination instead of silently using a stale template. */
export function createRuleFormulaBindingReader(entries: readonly Immutable<RuleFormulaBindingEntry>[], budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  const sheets = new Map<string, Map<string, Map<string, readonly Immutable<StructuralFormulaBinding>[]>>>();
  for (const input of entries) {
    if (!input.sheetId || !input.ruleId || !input.formula.startsWith("=")) throw new TypeError("Invalid rule formula binding identity.");
    budget.charge("maxExpressionSteps", input.sheetId.length + input.ruleId.length + input.formula.length);
    budget.charge("maxMaterializedCells", 3 + input.bindings.length);
    for (const binding of input.bindings) {
      budget.charge("maxMaterializedCells", binding.transforms.length + 1);
      budget.charge("maxExpressionSteps", binding.basis.formula.length);
      if (binding.basis.host.id !== input.sheetId) throw new TypeError("Rule formula binding host mismatch.");
    }
    const entry = ownData(input);
    let rules = sheets.get(entry.sheetId);
    if (!rules) { rules = new Map(); sheets.set(entry.sheetId, rules); }
    let formulas = rules.get(entry.ruleId);
    if (!formulas) { formulas = new Map(); rules.set(entry.ruleId, formulas); }
    if (formulas.has(entry.formula)) throw new TypeError("Duplicate rule formula binding identity.");
    formulas.set(entry.formula, entry.bindings);
  }
  return Object.freeze({
    resolve(owner: {readonly sheetId: string; readonly ruleId: string; readonly formula: string; readonly cell: Immutable<CellCoord>}) {
      budget.charge("maxDependencyEdges", 1);
      const bindings = sheets.get(owner.sheetId)?.get(owner.ruleId)?.get(owner.formula);
      if (!bindings) return undefined;
      let found: Immutable<StructuralFormulaBinding> | undefined;
      for (const binding of bindings) {
        budget.charge("maxCellReads", 1);
        const {start, end} = binding.range, {row, col} = owner.cell;
        if (row < start.row || row > end.row || col < start.col || col > end.col) continue;
        if (found) throw new TypeError("Ambiguous rule formula binding destination.");
        found = binding;
      }
      if (!found) throw new TypeError("Missing rule formula binding destination.");
      return readStructuralFormulaBinding(found, owner.cell, budget, registry);
    },
  });
}
