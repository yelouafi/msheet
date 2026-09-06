import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import { rewriteStructuralGeneratedFormulaReferences } from "./structural-generated-formula-references";
import { getNamedRangeScope } from "@msheet/core/named-ranges";
import type { AuthoredName as NamedRange } from "../model/workbook";
import { prepareStructuralNameBindings, extendStructuralNameBindings } from "./structural-name-bindings";
import { rewriteFormulaReferenceCoordinates } from "@msheet/formula-language";
import type { AxisSplice } from "../internal/axis-splice";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { rewriteStructuralFormulaReferences } from "./structural-formula-references";

/** Project the current definition and preserve independent existing callers.
 * The authoring sheet supplies workbook-scoped default semantics for new callers;
 * historical programs retain each existing caller's own reference sheet. */
export function prepareStructuralNameFormulas(names: Readonly<Record<string, Immutable<NamedRange>>>,
  sheets: Readonly<Record<string, {readonly id: string; readonly name: string; readonly gridRows: number; readonly gridCols: number}>>, targetId: string, axis: "row" | "col", splice: AxisSplice,
  budget: CalculationBudget, generatedRegions?: readonly GeneratedReferenceRegion[]) {
  const result: Record<string, Immutable<NamedRange>> = Object.create(null);
  let changed = false;
  for (const [key, name] of Object.entries(names)) {
    budget.charge("maxMaterializedCells", 1);
    result[key] = name;
    if (name.refersTo === undefined || name.referenceError) continue;
    const scope = getNamedRangeScope(name);
    // Empty is not a valid sheet name, so it identifies unqualified references
    // in workbook-scoped expressions without colliding with explicit sheets.
    const host = scope.kind === "worksheet" ? sheets[scope.sheetId]?.name : "";
    if (host === undefined) throw new TypeError("Missing formula-name scope worksheet.");
    let callerDependent = false;
    budget.charge("maxExpressionSteps", name.refersTo.length);
    rewriteFormulaReferenceCoordinates(name.refersTo, {hostSheetName: host, targetSheetName: null,
      mapRange(start, end, anchors) {
        budget.charge("maxDependencyEdges", 1);
        if (anchors.sheetName === "" || !(axis === "row" ? anchors.start.absRow && anchors.end.absRow : anchors.start.absCol && anchors.end.absCol))
          callerDependent = true;
        return {start, end};
      }});
    const target = sheets[targetId];
    if (!target || !sheets[name.sheetId]) throw new TypeError("Missing formula-name authoring or target worksheet.");
    const formulaBindings = name.formulaBindings
      ? extendStructuralNameBindings(name.formulaBindings, target, axis, splice, budget, generatedRegions)
      : callerDependent ? prepareStructuralNameBindings(name, Object.values(sheets), target, axis, splice, budget, generatedRegions) : undefined;
    const defaultHost = scope.kind === "worksheet" ? host : sheets[name.sheetId].name;
    const refersTo = generatedRegions?.length ? rewriteStructuralGeneratedFormulaReferences(name.refersTo, defaultHost, target.name, generatedRegions, axis, splice, budget)
      : rewriteStructuralFormulaReferences(name.refersTo, defaultHost, target.name, axis, splice, budget);
    const anchor = name.baseCell ?? name.start;
    const baseCell = name.sheetId === targetId ? {...anchor, [axis]: splice.mapIndex(anchor[axis]) ?? Math.min(splice.index, splice.nextSize - 1)} : anchor;
    const next = {...name, refersTo, baseCell, ...(formulaBindings ? {formulaBindings} : {})};
    if (!equalData(next, name)) {result[key] = ownData(next); changed = true;}
  }
  return changed ? ownData(result) : names;
}
