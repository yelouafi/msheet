import {normalizeBounds} from "@msheet/core/bounds";
import type {CellCoord} from "@msheet/core/types";
import {parse, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {tokenize} from "@msheet/formula/tokenizer";
import {createCandidateValidationFormulaReader} from "./create-candidate-validation-formula-reader";
import {createCandidateValidationListReader} from "./create-candidate-validation-list-reader";
import {createRuleFormulaBindingReader} from "./features/rule-formula-binding-reader";
import {validationFormulaBasis, validationListFormula} from "./features/validation-formula-basis";
import type {AuthoredDataValidationRule, WorkbookState} from "./model/workbook";
import type {CalculationBudget, CalculationLimits} from "./model/calculation-limits";
import type {Immutable} from "./internal/owned-data";

/** One settled pass owns bindings, formula evaluation and clipped-area list memoization.
 * Bound formulas are instantiated at the cell; templates retain their authored basis. */
export function createRuleCellListReader(state: Immutable<WorkbookState>, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, budget: CalculationBudget) {
  let formulas: ReturnType<typeof createCandidateValidationFormulaReader> | undefined;
  const bindings = new Map<object, ReturnType<typeof createRuleFormulaBindingReader>>();
  const areas = new Map<string, ReturnType<ReturnType<typeof createCandidateValidationListReader>>>();
  type List = ReturnType<ReturnType<typeof createCandidateValidationListReader>>;
  const absolute = new Map<object, false | Map<string, List>>();
  return (rule: Immutable<AuthoredDataValidationRule>, sheetId: string, cell: Immutable<CellCoord>) => {
    if (rule.condition.kind !== "list") throw new TypeError("Expected a validation list.");
    const source = rule.condition.source, formula = validationListFormula(rule.condition);
    let fixed: false | Map<string, List> | undefined;
    if (source.kind === "reference" && rule.formulaBindings === undefined) {
      fixed = absolute.get(rule);
      if (fixed === undefined) {
        budget.charge("maxExpressionSteps", source.formula.length);
        budget.charge("maxMaterializedCells", 1);
        fixed = isFullyAbsoluteReference(source.formula) ? new Map<string, List>() : false;
        absolute.set(rule, fixed);
      }
      const cached = fixed && fixed.get(sheetId);
      if (cached) return cached;
    }
    const remember = (result: List) => {
      if (fixed) {budget.charge("maxMaterializedCells", 1); fixed.set(sheetId, result);}
      return result;
    };
    let reader = bindings.get(rule);
    if (!reader && rule.formulaBindings !== undefined) {
      budget.charge("maxMaterializedCells", rule.formulaBindings.length + 1);
      reader = createRuleFormulaBindingReader(rule.formulaBindings.map(slot => ({...slot, sheetId, ruleId: rule.id})), budget, registry);
      bindings.set(rule, reader);
    }
    const bound = formula === undefined ? undefined : reader?.resolve({sheetId, ruleId: rule.id, formula, cell});
    const anchor = bound === undefined ? validationFormulaBasis(rule.condition).anchor ?? normalizeBounds(rule.ranges[0]).topLeft : cell;
    const formulaReader = () => formulas ??= createCandidateValidationFormulaReader(state, registry, limits, budget);
    const target = source.kind === "reference"
      ? formulaReader().resolveListFormula(bound ?? source.formula, sheetId, cell, rule.id, anchor) : undefined;
    const key = target && "areas" in target ? JSON.stringify(target.areas.map(({sheetId: id, range: {start, end}}) => {
      const sheet = state.document.sheets[id];
      return [id, Math.min(start.row, end.row), Math.min(start.col, end.col),
        Math.min(Math.max(start.row, end.row), sheet.gridRows - 1), Math.min(Math.max(start.col, end.col), sheet.gridCols - 1)];
    })) : undefined;
    if (key !== undefined) {
      const cached = areas.get(key);
      if (cached) return remember(cached);
    }
    const result = createCandidateValidationListReader(state, sheetId, budget, (name, captured) => captured === undefined
      ? formulaReader().resolveListName(name, sheetId, cell, rule.id)
      : formulaReader().resolveListFormula(captured, sheetId, cell, rule.id),
    bound !== undefined && source.kind === "namedRange" ? {name: source.name, formula: bound} : undefined,
    () => target ?? {error: "unresolved"})(source);
    if (key !== undefined) {budget.charge("maxMaterializedCells", 1); areas.set(key, result);}
    return remember(result);
  };
}

/** Whole-axis parser endpoints pin the unused axis themselves. */
function isFullyAbsoluteReference(formula: string) {
  const ast = parse(tokenize(formula.slice(1), {decimalSeparator: "."}));
  const refs = ast.type === "cellRef" ? [ast.ref] : ast.type === "range" ? [ast.start, ast.end] : [];
  return refs.length > 0 && refs.every(ref => ref.absRow && ref.absCol);
}
