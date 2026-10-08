import type { NamedRangeScope, SelectionRange } from "@msheet/core/types";
import type { AuthoredName as NamedRange } from "../model/workbook";
import { resolveStoredName } from "./names";
import { readStaticReferenceName } from "./static-reference-name";
import { ownData, type Immutable } from "../internal/owned-data";
import {decodeNameReferenceScope} from "./name-reference-scope";
import type { CalculationBudget } from "../model/calculation-limits";

export type StaticNamedReference =
  | {readonly status: "resolved"; readonly areas: readonly {readonly sheetId: string; readonly range: Immutable<SelectionRange>}[]}
  | {readonly status: "unresolved"; readonly reason: "missingName" | "missingSheet" | "deletedReference" | "notStaticReference"};

/** Exact static targets from a captured name/sheet catalog. Coordinates remain
 * logical references, including beyond the current grid; placement is not read. */
export function resolveStaticNamedReference(names: Readonly<Record<string, Immutable<NamedRange>>>,
  sheets: Readonly<Record<string, {readonly name: string}>>, sheetId: string, name: string,
  budget: CalculationBudget, qualifier?: string, workbookName: string | null = null, scope?: Immutable<NamedRangeScope>): Immutable<StaticNamedReference> {
  if (typeof sheetId !== "string" || typeof name !== "string") throw new TypeError("Expected a worksheet and defined name.");
  const exactScope = scope === undefined ? undefined : decodeNameReferenceScope(scope, sheets, budget);
  const failed = (reason: Extract<StaticNamedReference, {status: "unresolved"}>["reason"]) => ownData({status: "unresolved" as const, reason});
  if (!Object.hasOwn(sheets, sheetId)) return failed("missingSheet");
  budget.charge("maxExpressionSteps", name.length);
  const target = resolveStoredName(names, name, sheetId, qualifier, name => {
    for (const id of Object.keys(sheets)) {
      budget.charge("maxExpressionSteps", sheets[id].name.length + name.length);
      if (sheets[id].name.toUpperCase() === name.toUpperCase()) return id;
    }
    return undefined;
  }, workbookName, exactScope);
  if (!target) return failed("missingName");
  if (target.referenceError) return failed("deletedReference");
  if (!Object.hasOwn(sheets, target.sheetId)) return failed("missingSheet");
  if (target.refersTo === undefined) {
    budget.charge("maxMaterializedCells", 1);
    return ownData({status: "resolved", areas: [{sheetId: target.sheetId, range: {
      start: {row: Math.min(target.start.row, target.end.row), col: Math.min(target.start.col, target.end.col)},
      end: {row: Math.max(target.start.row, target.end.row), col: Math.max(target.start.col, target.end.col)},
    }}]});
  }
  if (target.formulaBindings !== undefined) return failed("notStaticReference");
  const references = readStaticReferenceName(target.refersTo, budget);
  if (!references) return failed("notStaticReference");
  const ids = new Map<string, string>();
  for (const id of Object.keys(sheets)) {
    budget.charge("maxMaterializedCells", 1);
    budget.charge("maxExpressionSteps", sheets[id].name.length);
    ids.set(sheets[id].name.toUpperCase(), id);
  }
  const areas = [];
  for (const reference of references) {
    budget.charge("maxMaterializedCells", 1);
    const id = ids.get(reference.sheetName.toUpperCase());
    if (!id) return failed("missingSheet");
    areas.push({sheetId: id, range: reference.range});
  }
  return ownData({status: "resolved", areas});
}
