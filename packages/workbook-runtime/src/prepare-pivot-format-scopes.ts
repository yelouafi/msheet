import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { createPivotRuleFormulaReader } from "./features/pivot-rule-formula-reader";
import { collectRuleFormulas } from "./features/document-rule-formula-slots";
import type { AuthoredConditionalFormatRule as ConditionalFormatRule } from "./model/workbook";
import { updatePivotRuleFormulas } from "./features/update-pivot-rule-formulas";
import { movePivotFormulaProgram } from "./features/pivot-formula-program";
import { preparePivotConditionalFormatCoverage } from "./features/pivot-conditional-format-coverage";
import { equalData } from "./internal/equal-data";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import type { WorkbookState } from "./model/workbook";

/** Synchronize semantic scopes against the retained or refreshed result which
 * will be published. Moves transfer ownership; deletion removes owned rules. */
export function preparePivotFormatScopes(state: Immutable<WorkbookState>, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView): Immutable<WorkbookState> {
  if (!Object.values(state.document.sheets).some(sheet => sheet.conditionalFormats?.some(rule => rule.scope))) return state;
  const local = new Map<string, Immutable<ConditionalFormatRule>[]>();
  const moved = new Map<string, Immutable<ConditionalFormatRule>[]>();
  const membershipChanged = new Set<string>();
  for (const sheetId of state.document.sheetOrder) {
    const sheet = state.document.sheets[sheetId];
    budget.charge("maxMaterializedCells", 1 + (sheet.conditionalFormats?.length ?? 0));
    const rules: Immutable<ConditionalFormatRule>[] = [];
    local.set(sheet.id, rules);
    const sourceRules = [...(sheet.conditionalFormats ?? [])];
    // A transfer must preserve source precedence, not incidental storage order.
    // Local-only sheets retain their original representation and sharing.
    if (sourceRules.some(rule => rule.scope && state.document.pivotTables[rule.scope.pivotTableId]?.sheetId !== sheet.id))
      sourceRules.sort((a, b) => {budget.charge("maxDependencyEdges", 1); return a.priority - b.priority;});
    for (const rule of sourceRules) {
      budget.charge("maxDependencyEdges", 1);
      if (!rule.scope) {rules.push(rule); continue;}
      const pivot = state.document.pivotTables[rule.scope.pivotTableId];
      if (!pivot) {membershipChanged.add(sheet.id); continue;}
      const target = state.document.sheets[pivot.sheetId];
      if (!target) throw new TypeError("Scoped Pivot worksheet does not exist.");
      const result = state.calculation.pivots[pivot.id];
      budget.charge("maxMaterializedCells", (result?.definition ?? pivot.definition).measures.length);
      const measureIds = (result?.definition ?? pivot.definition).measures.map(measure => measure.id);
      // A removed measure keeps its semantic rule with empty coverage, matching
      // an existing measure with no current values. Creation validates it first.
      const ranges = measureIds.includes(rule.scope.measureId) ? preparePivotConditionalFormatCoverage(rule.scope, pivot.sheetId,
        {id: pivot.id, sheetId: pivot.sheetId, anchor: pivot.anchor, measureIds, cells: result?.layout.cells ?? []},
        {rows: target.gridRows, cols: target.gridCols}, budget) : [];
      // Materialized coverage can change independently of a formula's basis.
      // Capture a basis even for an empty measure: its report origin is the
      // deterministic fallback. Later refreshes never choose another basis.
      const formulas = collectRuleFormulas({family: "conditionalFormat", value: rule.condition}, budget);
      const formulaAnchor = rule.formulaAnchor ?? (formulas.length ? ranges[0]?.start ?? pivot.anchor : undefined);
      const pivotFormulas = rule.pivotFormulas
        ? ownData({...rule.pivotFormulas, slots: rule.pivotFormulas.slots.map(slot => ({...slot,
          program: movePivotFormulaProgram(slot.program, {host: {id: target.id, name: target.name}, anchor: pivot.anchor}, budget)}))})
        : formulaAnchor && formulas.length
          ? updatePivotRuleFormulas(undefined, {definition: {scope: rule.scope, condition: rule.condition, formulaAnchor},
            placement: {sheetId: target.id, sheetName: target.name, anchor: pivot.anchor}}, budget) : undefined;
      if (pivotFormulas?.slots.some(slot => slot.program.transforms.some(step => step.kind === "move" || step.kind === "structural" && step.lane !== undefined))) {
        createPivotRuleFormulaReader({scope: rule.scope, condition: rule.condition, formulas: pivotFormulas,
          report: {id: pivot.id, sheetId: target.id, sheetName: target.name, anchor: pivot.anchor,
            measureIds, cells: result?.layout.cells ?? []}, grid: {rows: target.gridRows, cols: target.gridCols}}, budget, registry).preflight();
      }
      const next = equalData(ranges, rule.ranges) && formulaAnchor === rule.formulaAnchor && equalData(pivotFormulas, rule.pivotFormulas) ? rule
        : ownData({...rule, ranges, ...(formulaAnchor === undefined ? {} : {formulaAnchor}), ...(pivotFormulas === undefined ? {} : {pivotFormulas})});
      if (sheet.id === target.id) rules.push(next);
      else {
        membershipChanged.add(sheet.id); membershipChanged.add(target.id);
        const transferred = moved.get(target.id) ?? [];
        transferred.push(next); moved.set(target.id, transferred);
      }
    }
  }
  let sheets = state.document.sheets;
  for (const sheet of Object.values(sheets)) {
    const retained = local.get(sheet.id)!;
    if (membershipChanged.has(sheet.id)) retained.sort((a, b) => {budget.charge("maxDependencyEdges", 1); return a.priority - b.priority;});
    const rules = [...retained, ...(moved.get(sheet.id) ?? [])];
    const next = membershipChanged.has(sheet.id) ? rules.map((rule, priority) => rule.priority === priority ? rule : ownData({...rule, priority})) : rules;
    if (!equalData(next, sheet.conditionalFormats ?? [])) {
      budget.charge("maxMaterializedCells", next.length + 1);
      sheets = ownData({...sheets, [sheet.id]: {...sheet, conditionalFormats: next}});
    }
  }
  return sheets === state.document.sheets ? state : ownData({...state, document: {...state.document, sheets}});
}
