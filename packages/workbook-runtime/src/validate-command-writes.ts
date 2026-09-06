import { AxisSplice } from "./internal/axis-splice";
import { createRuleFormulaBindingReader } from "./features/rule-formula-binding-reader";
import { normalizeBounds } from "@msheet/core/bounds";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { ValidationStep } from "./model/validation-step";
import { prepareRowDestinations } from "./internal/row-permutation";
import { checkDataValidation, selectDataValidationRule } from "./features/data-validation-check";
import { readCandidateCell } from "./features/candidate-cell";
import { createCandidateValidationListReader } from "./create-candidate-validation-list-reader";
import { createCandidateValidationFormulaReader } from "./create-candidate-validation-formula-reader";
import { readStoredCell } from "./internal/cell-store";
import { ownData, type Immutable } from "./internal/owned-data";
import type { WorkbookState, AuthoredCell } from "./model/workbook";
import { storeValue } from "./model/value";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import type { WorkbookValidationIssue } from "./validation-issue";

/** Validate explicit writes once, against the fully settled outer candidate.
 * Batch members may temporarily violate a rule. Only surviving coordinates and
 * final rule definitions participate; derived recalculation is not user input. */
export function validateCommandWrites(state: Immutable<WorkbookState>, steps: readonly Immutable<ValidationStep>[],
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget) {
  const targets = new Map<string, Map<string, {row: number; col: number}>>();
  for (const step of steps) {
    if (step.structuralSplice) {
      const {sheetId, axis, kind, size, index, count} = step.structuralSplice;
      if (axis !== "row" && axis !== "col") throw new TypeError("Invalid validation splice axis.");
      const splice = new AxisSplice(kind, size, index, count), pending = targets.get(sheetId);
      if (pending?.size) {
        const next = new Map<string, {row: number; col: number}>();
        for (const coord of pending.values()) {
          budget.charge("maxMaterializedCells", 1);
          const destination = splice.mapIndex(coord[axis]);
          if (destination === null) continue;
          const projected = {...coord, [axis]: destination};
          next.set(`${projected.row}:${projected.col}`, projected);
        }
        targets.set(sheetId, next);
      }
      continue;
    }
    const member = step.command;
    if (step.rowPermutation) {
      const {sheetId, bounds, sourceRows} = step.rowPermutation, pending = targets.get(sheetId);
      if (pending?.size) {
        const destinations = prepareRowDestinations(bounds, sourceRows, budget), next = new Map<string, {row: number; col: number}>();
        for (const coord of pending.values()) {
          budget.charge("maxMaterializedCells", 1);
          const row = coord.col >= bounds.topLeft.col && coord.col <= bounds.bottomRight.col ? destinations.get(coord.row) ?? coord.row : coord.row;
          next.set(`${row}:${coord.col}`, {row, col: coord.col});
        }
        targets.set(sheetId, next);
      }
      continue;
    }
    if (member.kind === "cells.merge") {
      const pending = targets.get(member.sheetId);
      if (pending) {
        const {topLeft, bottomRight} = normalizeBounds(member.range);
        for (const [key, coord] of pending) {
          budget.charge("maxCellReads", 1);
          if (coord.row < topLeft.row || coord.row > bottomRight.row || coord.col < topLeft.col || coord.col > bottomRight.col) continue;
          const anchor = member.mode === "horizontal" ? coord.col === topLeft.col
            : member.mode === "vertical" ? coord.row === topLeft.row : coord.row === topLeft.row && coord.col === topLeft.col;
          if (!anchor) pending.delete(key);
        }
      }
      continue;
    }
    if (member.kind !== "cells.write") continue;
    const sheet = state.document.sheets[member.sheetId];
    if (!sheet?.dataValidationRules?.length) continue;
    let cells = targets.get(member.sheetId);
    if (!cells) targets.set(member.sheetId, cells = new Map());
    for (const {row, col} of member.writes) {
      budget.charge("maxMaterializedCells", 1);
      cells.set(`${row}:${col}`, {row, col});
    }
  }
  const issues: WorkbookValidationIssue[] = [];
  let formulas: ReturnType<typeof createCandidateValidationFormulaReader> | undefined;
  const bindingReaders = new Map<object, ReturnType<typeof createRuleFormulaBindingReader>>();
  for (const [sheetId, cells] of targets) {
    const sheet = state.document.sheets[sheetId];
    for (const coord of cells.values()) {
      const rule = selectDataValidationRule(sheet.dataValidationRules!, coord, budget);
      if (!rule) continue;
      const authored = readStoredCell<AuthoredCell>(sheet.cells, coord.row, coord.col);
      const content = authored.present ? authored.value.content : {kind: "literal" as const, input: "", value: null};
      const cell = readCandidateCell({cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
        generated: state.calculation.generated[sheetId]}, coord.row, coord.col, budget);
      const anchor = rule.condition.kind === "number" || rule.condition.kind === "customFormula"
        ? rule.condition.formulaAnchor ?? normalizeBounds(rule.ranges[0]).topLeft : coord;
      let bindings = bindingReaders.get(rule);
      if (!bindings && rule.formulaBindings !== undefined) {
        budget.charge("maxMaterializedCells", rule.formulaBindings.length + 1);
        bindings = createRuleFormulaBindingReader(rule.formulaBindings.map(slot => ({...slot, sheetId, ruleId: rule.id})), budget, registry);
        bindingReaders.set(rule, bindings);
      }
      const evaluate = (formula: string) => {
        formulas ??= createCandidateValidationFormulaReader(state, registry, limits, budget);
        const resolved = bindings?.resolve({sheetId, ruleId: rule.id, formula, cell: coord});
        return formulas.evaluate(resolved ?? formula, sheetId, coord, resolved === undefined ? anchor : coord, rule.id);
      };
      const list = createCandidateValidationListReader(state, sheetId, budget, name => {
        formulas ??= createCandidateValidationFormulaReader(state, registry, limits, budget);
        return formulas.resolveListName(name, sheetId, coord, rule.id);
      });
      const decision = checkDataValidation(rule, {input: content.kind === "formula" ? content.formula : content.input,
        content, value: storeValue(cell?.value ?? null)}, state.document.settings.locale,
      {resolveList: list, evaluateOperand: formula => evaluate(formula).operand, evaluateCustom: formula => evaluate(formula).custom}, budget);
      if (!decision.valid) issues.push(ownData({sheetId, ...coord, ruleId: rule.id, behavior: rule.invalidBehavior,
        ...(decision.message ? {message: decision.message} : {}), ...(decision.sourceError ? {sourceError: decision.sourceError} : {})}));
    }
  }
  return ownData(issues);
}
