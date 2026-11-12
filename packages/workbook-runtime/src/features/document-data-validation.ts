import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import { collectRuleFormulas, decodeDocumentRuleFormulaSlots } from "./document-rule-formula-slots";
import type { CellCoord, DataValidationCondition, DataValidationListSource, DataValidationNumericMode, DataValidationOperand, DataValidationRule } from "@msheet/core/types";
import { isValidDataValidationLiteralOperandValue } from "@msheet/data-validation";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";

type Grid = {readonly rows: number; readonly cols: number};
const unboundedGrid: Grid = {rows: MAX_ROWS, cols: MAX_COLS};

function list(input: unknown, budget: CalculationBudget): unknown[] {
  if (!Array.isArray(input)) throw new TypeError("Expected a document validation list.");
  budget.charge("maxMaterializedCells", input.length);
  const result: unknown[] = [];
  for (let index = 0; index < input.length; index++) {
    const field = Object.getOwnPropertyDescriptor(input, String(index));
    if (!field || !("value" in field)) throw new TypeError("Invalid document validation list entry.");
    result.push(field.value);
  }
  return result;
}
function coord(input: unknown, grid: Grid): CellCoord {
  const value = record(input, ["row", "col"]);
  if (typeof value.row !== "number" || typeof value.col !== "number"
    || !Number.isSafeInteger(value.row) || !Number.isSafeInteger(value.col)
    || value.row < 0 || value.col < 0 || value.row >= grid.rows || value.col >= grid.cols) throw new TypeError("Invalid validation coordinate.");
  return {row: value.row, col: value.col};
}
function range(input: unknown, grid: Grid) {
  const value = record(input, ["start", "end"]);
  return {start: coord(value.start, grid), end: coord(value.end, grid)};
}
function formula(input: unknown): string {
  if (typeof input !== "string" || !input.startsWith("=") || input.length <= 1) throw new TypeError("Invalid validation formula.");
  return input;
}
function operand(input: unknown, mode: DataValidationNumericMode): DataValidationOperand {
  const value = record(input, ["kind", "value", "formula"]);
  if (value.kind === "formula") {
    record(value, ["kind", "formula"]);
    return {kind: "formula", formula: formula(value.formula)};
  }
  record(value, ["kind", "value"]);
  if (value.kind !== "literal" || typeof value.value !== "number" || !isValidDataValidationLiteralOperandValue(value.value, mode)) throw new TypeError("Invalid validation operand.");
  return {kind: "literal", value: value.value};
}
function strings(input: unknown, budget: CalculationBudget): string[] {
  return list(input, budget).map(value => {
    if (typeof value !== "string") throw new TypeError("Invalid validation list value.");
    return value;
  });
}
function source(input: unknown, budget: CalculationBudget): DataValidationListSource {
  const value = record(input, ["kind", "values", "sheetId", "range", "broken", "name"]);
  if (value.kind === "literal") {
    record(value, ["kind", "values"]);
    return {kind: "literal", values: strings(value.values, budget)};
  }
  if (value.kind === "namedRange") {
    record(value, ["kind", "name"]);
    if (typeof value.name !== "string" || !value.name.trim()) throw new TypeError("Invalid validation named source.");
    return {kind: "namedRange", name: value.name};
  }
  record(value, ["kind", "sheetId", "range", "broken"]);
  if (value.kind !== "range" || typeof value.sheetId !== "string" || !value.sheetId.length) throw new TypeError("Invalid validation range source.");
  if (value.broken !== undefined && record(value.broken, ["code"]).code !== "deletedRange") throw new TypeError("Invalid validation broken source.");
  return {kind: "range", sheetId: value.sheetId, range: range(value.range, unboundedGrid),
    ...(value.broken === undefined ? {} : {broken: {code: "deletedRange"}})};
}
function condition(input: unknown, grid: Grid, budget: CalculationBudget): DataValidationCondition {
  const value = record(input, ["kind", "source", "values", "mode", "operator", "operand", "operand2", "formula", "formulaAnchor"]);
  if (value.kind === "boolean") { record(value, ["kind"]); return {kind: "boolean"}; }
  if (value.kind === "list") {
    record(value, ["kind", "source", "values"]);
    const decodedSource = source(value.source, budget);
    const values = value.values === undefined ? undefined : strings(value.values, budget);
    if (values !== undefined && (decodedSource.kind !== "literal" || values.length !== decodedSource.values.length
      || values.some((item, index) => item !== decodedSource.values[index]))) throw new TypeError("Validation list aliases disagree.");
    return {kind: "list", source: decodedSource, ...(values === undefined ? {} : {values})};
  }
  if (value.kind === "customFormula") {
    record(value, ["kind", "formula", "formulaAnchor"]);
    return {kind: "customFormula", formula: formula(value.formula), formulaAnchor: coord(value.formulaAnchor, grid)};
  }
  record(value, ["kind", "mode", "operator", "operand", "operand2", "formulaAnchor"]);
  if (value.kind !== "number" || typeof value.mode !== "string" || !["wholeNumber", "decimal", "date", "time", "textLength"].includes(value.mode)
    || typeof value.operator !== "string" || !["equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual", "between", "notBetween"].includes(value.operator)) throw new TypeError("Invalid numeric validation condition.");
  const between = value.operator === "between" || value.operator === "notBetween";
  if (between !== (value.operand2 !== undefined)) throw new TypeError("Invalid second validation operand.");
  const mode = value.mode as DataValidationNumericMode;
  return {kind: "number", mode, operator: value.operator, operand: operand(value.operand, mode),
    ...(value.operand2 === undefined ? {} : {operand2: operand(value.operand2, mode)}),
    ...(value.formulaAnchor === undefined ? {} : {formulaAnchor: coord(value.formulaAnchor, grid)})} as DataValidationCondition;
}
function message(input: unknown) {
  const value = record(input, ["title", "message"]);
  if (value.title !== undefined && typeof value.title !== "string" || value.message !== undefined && typeof value.message !== "string") throw new TypeError("Invalid validation message.");
  return {...(typeof value.title === "string" ? {title: value.title} : {}), ...(typeof value.message === "string" ? {message: value.message} : {})};
}

/** Decode owned rule data without reanchoring formulas, rewriting source ranges,
 * deduplicating list values or resolving references against a partial catalog.
 * The loader must resolve live range/named sources after every owner is decoded. */
export function decodeDocumentDataValidation(input: unknown, grid: Grid, budget: CalculationBudget, hostId = "", allowDeferred = false) {
  if (![grid.rows, grid.cols].every(value => Number.isSafeInteger(value) && value > 0)) throw new TypeError("Invalid validation grid.");
  const ids = new Set<string>();
  const rules = list(input, budget).map(item => {
    const value = record(item, ["id", "ranges", "condition", "presentation", "invalidBehavior", "allowBlank", "inputMessage", "errorMessage", "formulaBindings"]);
    if (typeof value.id !== "string" || !value.id.trim() || ids.has(value.id)) throw new TypeError("Invalid validation identity.");
    ids.add(value.id);
    const ranges = list(value.ranges, budget).map(item => range(item, unboundedGrid));
    if (!ranges.length) throw new TypeError("Validation requires coverage.");
    const decodedCondition = condition(value.condition, unboundedGrid, budget);
    if (value.invalidBehavior !== "allow" && value.invalidBehavior !== "warn" && value.invalidBehavior !== "reject" || typeof value.allowBlank !== "boolean") throw new TypeError("Invalid validation behavior.");
    if (value.presentation !== undefined && record(value.presentation, ["kind"]).kind !== "checkbox") throw new TypeError("Invalid validation presentation.");
    if (value.formulaBindings !== undefined && !hostId) throw new TypeError("Formula bindings require a document sheet owner.");
    const formulaBindings = value.formulaBindings === undefined ? undefined : decodeDocumentRuleFormulaSlots(value.formulaBindings,
      collectRuleFormulas({family: "validation", value: decodedCondition}, budget), hostId, ranges, grid, budget, allowDeferred);
    return {id: value.id, ranges, ...(formulaBindings === undefined ? {} : {formulaBindings}), condition: decodedCondition, invalidBehavior: value.invalidBehavior, allowBlank: value.allowBlank,
      ...(value.presentation === undefined ? {} : {presentation: {kind: "checkbox" as const}}),
      ...(value.inputMessage === undefined ? {} : {inputMessage: message(value.inputMessage)}),
      ...(value.errorMessage === undefined ? {} : {errorMessage: message(value.errorMessage)})} satisfies DataValidationRule;
  });
  return ownData(rules);
}
