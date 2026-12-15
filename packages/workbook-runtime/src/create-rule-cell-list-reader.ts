import {isCoordInBounds, normalizeBounds} from "@msheet/core/bounds";
import type {CellCoord} from "@msheet/core/types";
import {parse, translateFormulaReferences, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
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
  const formulaBasis = createRuleCellListFormulaReader(registry, budget);
  const areas = new Map<string, ReturnType<ReturnType<typeof createCandidateValidationListReader>>>();
  type List = ReturnType<ReturnType<typeof createCandidateValidationListReader>>;
  const absolute = new Map<object, false | Map<string, List>>();
  return (rule: Immutable<AuthoredDataValidationRule>, sheetId: string, cell: Immutable<CellCoord>) => {
    if (rule.condition.kind !== "list") throw new TypeError("Expected a validation list.");
    const source = rule.condition.source;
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
    const resolved = formulaBasis(rule, sheetId, cell);
    const bound = resolved?.bound, anchor = resolved?.anchor ?? cell;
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

/** Share bound-vs-template resolution with the editor read, without materializing a list. */
export function createRuleCellListFormulaReader(registry: FormulaFunctionRegistryReadView, budget: CalculationBudget) {
  const bindings = new Map<object, ReturnType<typeof createRuleFormulaBindingReader>>();
  return (rule: Immutable<AuthoredDataValidationRule>, sheetId: string, cell: Immutable<CellCoord>) => {
    const formula = validationListFormula(rule.condition);
    if (formula === undefined) return undefined;
    let reader = bindings.get(rule);
    if (!reader && rule.formulaBindings !== undefined) {
      budget.charge("maxMaterializedCells", rule.formulaBindings.length + 1);
      reader = createRuleFormulaBindingReader(rule.formulaBindings.map(slot => ({...slot, sheetId, ruleId: rule.id})), budget, registry);
      bindings.set(rule, reader);
    }
    // Editor targets can start outside the rule. Only covered cells require a
    // binding; elsewhere the authored template still defines the display basis.
    const bound = reader && rule.ranges.some(range => {
      budget.charge("maxCellReads", 1);
      return isCoordInBounds(normalizeBounds(range), cell);
    }) ? reader.resolve({sheetId, ruleId: rule.id, formula, cell}) : undefined;
    const anchor = bound === undefined ? validationFormulaBasis(rule.condition).anchor ?? normalizeBounds(rule.ranges[0]).topLeft : cell;
    return {formula, bound, anchor};
  };
}

export function readValidationListFormulaAt(state: Immutable<WorkbookState>, sheetId: string, ruleId: string, cell: Immutable<CellCoord>,
  registry: FormulaFunctionRegistryReadView, budget: CalculationBudget): string | null {
  const rules = state.document.sheets[sheetId].dataValidationRules ?? [];
  budget.charge("maxMaterializedCells", rules.length);
  const rule = rules.find(rule => rule.id === ruleId);
  if (rule?.condition.kind !== "list" || rule.condition.source.kind !== "reference") return null;
  const basis = createRuleCellListFormulaReader(registry, budget)(rule, sheetId, cell)!;
  budget.charge("maxExpressionSteps", basis.formula.length);
  return basis.bound ?? translateFormulaReferences(basis.formula, cell.row - basis.anchor.row, cell.col - basis.anchor.col);
}
