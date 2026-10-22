import {detachChartSource} from "../chart-series-source";
import { isStaticReferenceName } from "./static-reference-name";
import type { SheetObject } from "../model/chart";
import type { NamedRange } from "@msheet/core/types";
import { resolveStoredName } from "./names";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Match the saved chart source contract using the final name catalog. Scope
 * fallback remains valid; unresolved or computed sources detach, while static
 * qualified absolute reference expressions retain their name identity. */
export function prepareChartNameSources(objects: Readonly<Record<string, Immutable<SheetObject>>>,
  names: Readonly<Record<string, Immutable<NamedRange>>>, budget: CalculationBudget) {
  let next: Record<string, Immutable<SheetObject>> | undefined;
  for (const id in objects) {
    if (!Object.hasOwn(objects, id)) continue;
    budget.charge("maxCellReads", 1);
    const object = objects[id];
    if (object.kind !== "chart" || object.chart?.source?.kind !== "namedRange") continue;
    const source = object.chart.source;
    budget.charge("maxCellReads", source.name.length);
    const name = resolveStoredName(names, source.name, object.sheetId, undefined, () => undefined, null, source.scope);
    if (name && !name.referenceError && (name.refersTo === undefined || name.formulaBindings === undefined && isStaticReferenceName(name.refersTo, budget))) continue;
    if (!next) {
      next = Object.create(null) as Record<string, Immutable<SheetObject>>;
      for (const key in objects) {
        if (!Object.hasOwn(objects, key)) continue;
        budget.charge("maxMaterializedCells", 1);
        next[key] = objects[key];
      }
    }
    next[id] = ownData({...object, chart: detachChartSource(object.chart)});
  }
  return next ? ownData(next) : objects;
}
