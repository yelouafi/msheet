import {validationFormulaBasis, validationListFormula} from "./features/validation-formula-basis";
import {readAuthoredFormat} from "./features/authored-format-base";
import {readRangeCopySource} from "./range-copy-source";
import {isNumericValue} from "@msheet/core/numeric";
import {readCellEditorInput} from "./read-cell-editor-input";
import { AxisSplice } from "./internal/axis-splice";
import { CellShift } from "./internal/cell-shift";
import { createRuleFormulaBindingReader } from "./features/rule-formula-binding-reader";
import { isCoordInBounds, normalizeBounds } from "@msheet/core/bounds";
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
      const {sheetId, axis, kind, size, index, count, lane} = step.structuralSplice;
      if (axis !== "row" && axis !== "col") throw new TypeError("Invalid validation splice axis.");
      const shift = lane ? new CellShift(kind, axis, size, index, count, lane.start, lane.end) : undefined;
      const splice = shift ? undefined : new AxisSplice(kind, size, index, count), pending = targets.get(sheetId);
      if (pending?.size) {
        const next = new Map<string, {row: number; col: number}>();
        for (const coord of pending.values()) {
          budget.charge("maxMaterializedCells", 1);
          const destination = splice?.mapIndex(coord[axis]);
          const projected = shift ? shift.mapCoordinate(coord) : destination === null ? null : {...coord, [axis]: destination!};
          if (!projected) continue;
          next.set(`${projected.row}:${projected.col}`, projected);
        }
        targets.set(sheetId, next);
      }
      continue;
    }
    const member = step.command;
    if (step.rowCompaction) {
      const {sheetId, bounds, sourceRows} = step.rowCompaction, pending = targets.get(sheetId);
      if (pending?.size) {
        const destinations = new Map<number, number>(), next = new Map<string, {row: number; col: number}>();
        for (let offset = 0; offset < sourceRows.length; offset++) {
          budget.charge("maxMaterializedCells", 1); destinations.set(sourceRows[offset], bounds.topLeft.row + offset);
        }
        for (const coord of pending.values()) {
          budget.charge("maxMaterializedCells", 1);
          const row = isCoordInBounds(bounds, coord) ? destinations.get(coord.row) : coord.row;
          if (row !== undefined) next.set(`${row}:${coord.col}`, {row, col: coord.col});
        }
        targets.set(sheetId, next);
      }
      continue;
    }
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
    if (member.kind === "range.move") {
      if (!step.moveTargets) throw new TypeError("Move validation requires prepared target coverage.");
      const {source, destination} = step.moveTargets;
      // A move retires input at vacated and overwritten coordinates. All final
      // destination cells are added below, including prior inputs carried there.
      for (const [sheetId, bounds] of [[member.sourceSheetId, source], [member.targetSheetId, destination]] as const) {
        for (const [key, coord] of targets.get(sheetId) ?? []) {
          budget.charge("maxCellReads", 1);
          if (isCoordInBounds(bounds, coord)) targets.get(sheetId)!.delete(key);
        }
      }
    }
    if (member.kind !== "range.pasteSpecial" && member.kind !== "cells.write" && member.kind !== "cells.clearContent" && member.kind !== "range.copy" && member.kind !== "range.paste" && member.kind !== "range.move" && member.kind !== "range.fill" && member.kind !== "range.autofill") continue;
    const sheetId = (member.kind === "cells.write" || member.kind === "cells.clearContent" || (member.kind === "range.fill" || member.kind === "range.autofill")) ? member.sheetId : member.targetSheetId;
    const sheet = state.document.sheets[sheetId];
    if (!sheet?.dataValidationRules?.length) continue;
    let cells = targets.get(sheetId);
    if (!cells) targets.set(sheetId, cells = new Map());
    const coordinates = member.kind === "cells.write" ? member.writes : (function* () {
      if (member.kind === "cells.clearContent") {
        for (const range of member.ranges) {
          const bounds = normalizeBounds(range);
          for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row++)
            for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col++) yield {row, col};
        }
        return;
      }
      if (member.kind === "range.pasteSpecial") {
        if (!step.pasteTargets) throw new TypeError("Paste Special validation requires prepared target coverage.");
        yield* step.pasteTargets;
        return;
      }
      if ((member.kind === "range.fill" || member.kind === "range.autofill")) {
        if (!step.fillTargets) throw new TypeError("Fill validation requires prepared target coverage.");
        for (const bounds of step.fillTargets) for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row++)
          for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col++) yield {row, col};
        return;
      }
      if (member.kind === "range.move" || member.kind === "range.paste" && step.copyTargets) {
        const coverage = member.kind === "range.move" ? [step.moveTargets!.destination] : step.copyTargets!;
        for (const bounds of coverage) for (const rule of sheet.dataValidationRules ?? []) for (const range of rule.ranges) {
          budget.charge("maxExpressionSteps", 1);
          const covered = normalizeBounds(range);
          const top = Math.max(bounds.topLeft.row, covered.topLeft.row), bottom = Math.min(bounds.bottomRight.row, covered.bottomRight.row);
          const left = Math.max(bounds.topLeft.col, covered.topLeft.col), right = Math.min(bounds.bottomRight.col, covered.bottomRight.col);
          for (let row = top; row <= bottom; row++) for (let col = left; col <= right; col++) yield {row, col};
        }
        return;
      }
      const bounds = normalizeBounds(member.kind === "range.paste" ? readRangeCopySource(member.source).range : member.sourceRange), start = member.targetStart;
      const lastRow = start.row + bounds.bottomRight.row - bounds.topLeft.row;
      const lastCol = start.col + bounds.bottomRight.col - bounds.topLeft.col;
      for (let row = start.row; row <= lastRow; row++) for (let col = start.col; col <= lastCol; col++) yield {row, col};
    })();
    for (const {row, col} of coordinates) {
      budget.charge("maxMaterializedCells", 1);
      cells.set(`${row}:${col}`, {row, col});
    }
  }
  const issues: WorkbookValidationIssue[] = [];
  let formulas: ReturnType<typeof createCandidateValidationFormulaReader> | undefined;
  const rangeLists = new Map<object, ReturnType<ReturnType<typeof createCandidateValidationListReader>>>();
  const bindingReaders = new Map<object, ReturnType<typeof createRuleFormulaBindingReader>>();
  for (const [sheetId, cells] of targets) {
    const sheet = state.document.sheets[sheetId];
    if (!sheet?.dataValidationRules?.length) continue;
    for (const coord of cells.values()) {
      const rule = selectDataValidationRule(sheet.dataValidationRules!, coord, budget);
      if (!rule) continue;
      const authored = readStoredCell<AuthoredCell>(sheet.cells, coord.row, coord.col);
      const content = authored.present ? authored.value.content : {kind: "literal" as const, input: "", value: null};
      const cell = readCandidateCell({cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
        generated: state.calculation.generated[sheetId]}, coord.row, coord.col, budget);
      const basis = validationFormulaBasis(rule.condition);
      const anchor = basis.anchored
        ? basis.anchor ?? normalizeBounds(rule.ranges[0]).topLeft : coord;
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
      const listFormula = validationListFormula(rule.condition);
      const boundListFormula = listFormula === undefined ? undefined : bindings?.resolve({sheetId, ruleId: rule.id, formula: listFormula, cell: coord});
      const boundName = boundListFormula !== undefined && rule.condition.kind === "list" && rule.condition.source.kind === "namedRange"
        ? {name: rule.condition.source.name, formula: boundListFormula} : undefined;
      const list = createCandidateValidationListReader(state, sheetId, budget, (name, formula) => {
        formulas ??= createCandidateValidationFormulaReader(state, registry, limits, budget);
        return formula === undefined ? formulas.resolveListName(name, sheetId, coord, rule.id)
          : formulas.resolveListFormula(formula, sheetId, coord, rule.id);
      }, boundName);
      // Captured literals have canonical storage spelling, not authored locale
      // syntax. List rules compare the same text a user would type for the value.
      const input = content.kind === "formula" ? content.formula
        : rule.condition.kind === "list" && !content.source && cell && (isNumericValue(cell.value) || typeof cell.value === "boolean")
          ? readCellEditorInput({input: content.input, value: cell.value}, state.document.settings, registry, budget, readAuthoredFormat(sheet, coord.row, coord.col)) : content.input;
      const decision = checkDataValidation(rule, {input,
        content, value: storeValue(cell?.value ?? null)}, state.document.settings.locale,
      {resolveList: source => {
        // The settled candidate is fixed for this pass. Only explicit ranges
        // are coordinate independent; relative formula names are not.
        if (source.kind !== "range") return list(source);
        const cached = rangeLists.get(rule);
        if (cached) return cached;
        const resolved = list(source);
        budget.charge("maxMaterializedCells", 1);
        rangeLists.set(rule, resolved);
        return resolved;
      }, evaluateOperand: formula => evaluate(formula).operand, evaluateCustom: formula => evaluate(formula).custom}, budget);
      if (!decision.valid) issues.push(ownData({sheetId, ...coord, ruleId: rule.id, constraint: rule.condition.kind === "number" ? rule.condition.mode : rule.condition.kind, behavior: rule.invalidBehavior,
        ...(decision.message ? {message: decision.message} : {}), ...(decision.sourceError ? {sourceError: decision.sourceError} : {}),
        ...(decision.allowedValues ? {allowedValues: decision.allowedValues} : {})}));
    }
  }
  return ownData(issues);
}
