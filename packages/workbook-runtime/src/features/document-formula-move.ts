import {isCellCoordinate} from "@msheet/core/cell-address";
import {normalizeNamedRangeKey} from "@msheet/core/named-ranges";
import {readDocumentRecord as record} from "../model/document-record";
import {ownData} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {StructuralFormulaBinding} from "../model/rule-formula-binding";

type Move = Extract<StructuralFormulaBinding["transforms"][number], {kind: "move"}>;
function index(value: unknown) {
  if (typeof value !== "number" || !Number.isSafeInteger(value) || value < 0 || value >= Number.MAX_SAFE_INTEGER)
    throw new TypeError("Invalid formula move coordinate.");
  return value;
}
function point(input: unknown) {
  const value = record(input, ["row", "col"]); const point = {row: index(value.row), col: index(value.col)};
  if (!isCellCoordinate(point.row, point.col)) throw new TypeError("Invalid formula coordinate.");
  return point;
}
function label(input: unknown, budget: CalculationBudget) {
  if (typeof input !== "string" || !input.trim()) throw new TypeError("Invalid formula move name.");
  budget.charge("maxExpressionSteps", input.length); return input;
}
function names(input: unknown, seen: Set<string>, budget: CalculationBudget) {
  if (!Array.isArray(input) || Object.getPrototypeOf(input) !== Array.prototype) throw new TypeError("Invalid formula move name list.");
  budget.charge("maxMaterializedCells", input.length);
  const result: string[] = [];
  for (let i = 0; i < input.length; i++) {
    const field = Object.getOwnPropertyDescriptor(input, String(i));
    if (!field || !("value" in field)) throw new TypeError("Invalid formula move name entry.");
    const name = label(field.value, budget), key = normalizeNamedRangeKey(name);
    if (seen.has(key)) throw new TypeError("Conflicting formula move name scopes.");
    seen.add(key); result.push(name);
  }
  return result;
}

/** Historical move geometry and lexical-scope data, without invoking accessors. */
export function decodeDocumentFormulaMove(input: unknown, budget: CalculationBudget): Move {
  const value = record(input, ["kind", "sourceRange", "targetStart", "relocate", "nameScope", "preserveReferenceHost"]);
  if (value.kind !== "move" || typeof value.relocate !== "boolean") throw new TypeError("Invalid formula move transform.");
  if (value.preserveReferenceHost !== undefined && (typeof value.preserveReferenceHost !== "boolean" || !value.relocate))
    throw new TypeError("Invalid formula move reference-host preservation.");
  const range = record(value.sourceRange, ["start", "end"]);
  const sourceRange = {start: point(range.start), end: point(range.end)}, targetStart = point(value.targetStart);
  if (sourceRange.end.row < sourceRange.start.row || sourceRange.end.col < sourceRange.start.col)
    throw new TypeError("Invalid formula move range.");
  if (!isCellCoordinate(targetStart.row + sourceRange.end.row - sourceRange.start.row, targetStart.col + sourceRange.end.col - sourceRange.start.col)) throw new TypeError("Invalid formula move destination.");
  const raw = record(value.nameScope, ["sourceSheetId", "targetSheetId", "sourceSheetName", "targetSheetName", "sourceLocalNames",
    "unresolvedSourceNames", "shadowedWorkbookNames", "workbookQualifier"]);
  const seen = new Set<string>();
  const nameScope = {sourceSheetId: label(raw.sourceSheetId, budget), targetSheetId: label(raw.targetSheetId, budget),
    sourceSheetName: label(raw.sourceSheetName, budget), targetSheetName: label(raw.targetSheetName, budget),
    sourceLocalNames: names(raw.sourceLocalNames, seen, budget), unresolvedSourceNames: names(raw.unresolvedSourceNames, seen, budget),
    shadowedWorkbookNames: names(raw.shadowedWorkbookNames, seen, budget),
    workbookQualifier: raw.workbookQualifier === null ? null : label(raw.workbookQualifier, budget)};
  if (nameScope.sourceSheetId === nameScope.targetSheetId && (nameScope.sourceSheetName !== nameScope.targetSheetName || seen.size))
    throw new TypeError("Inconsistent same-sheet formula move scope.");
  if (nameScope.workbookQualifier && [nameScope.sourceSheetName, nameScope.targetSheetName]
    .some(name => normalizeNamedRangeKey(name) === normalizeNamedRangeKey(nameScope.workbookQualifier!)))
    throw new TypeError("Ambiguous formula move workbook qualifier.");
  return ownData({kind: "move", sourceRange, targetStart, relocate: value.relocate, nameScope,
    ...(value.preserveReferenceHost === undefined ? {} : {preserveReferenceHost: value.preserveReferenceHost})});
}
