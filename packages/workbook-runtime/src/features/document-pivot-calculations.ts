import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import { ownData, type Immutable } from "../internal/owned-data";
import type { AuthoredPivot, CalculatedPivot, PivotSource } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import { validateDocumentDerivedData } from "../model/document-derived-data";
import { decodeDocumentCalculatedPivot } from "./document-calculated-pivot";

/** With `disagreeing`, a saved result that differs from its recomputation from the
 * retained snapshot is recomputed and its id added there, not rejected.
 *
 * Join decoded owners and sources with their complete retained calculations.
 * Placement and source-record agreement with reconstructed cells are separate;
 * this participant has no worksheet reads or publication authority. */
export function decodeDocumentPivotCalculations(input: unknown,
  owners: Readonly<Record<string, Immutable<AuthoredPivot>>>,
  sources: Readonly<Record<string, Immutable<PivotSource>>>,
  locale: string, budget: CalculationBudget, numericBackend: NumericBackend = numberBackend,
  disagreeing?: Set<string>, inputsOnly = false) {
  if (!input || typeof input !== "object" || Array.isArray(input)
    || ![null, Object.prototype].includes(Object.getPrototypeOf(input))) throw new TypeError("Invalid Pivot calculation catalog.");
  const entries = Object.getOwnPropertyDescriptors(input), keys = Reflect.ownKeys(entries), ownerIds = Object.keys(owners);
  budget.charge("maxMaterializedCells", keys.length + ownerIds.length);
  if (keys.length !== ownerIds.length) throw new TypeError("Pivot calculations must cover every authored owner exactly once.");
  for (const key of keys) {
    if (typeof key !== "string" || !Object.hasOwn(owners, key) || !("value" in entries[key])) throw new TypeError("Invalid or orphaned Pivot calculation.");
  }
  const calculations: Record<string, Immutable<CalculatedPivot>> = Object.create(null);
  for (const id of ownerIds) {
    const owner = owners[id];
    if (!Object.hasOwn(sources, owner.sourceId)) throw new TypeError("Missing Pivot calculation source.");
    const source = sources[owner.sourceId];
    const calculation = decodeDocumentCalculatedPivot(entries[id].value, source, budget, numericBackend,
      disagreeing && (() => { disagreeing.add(id); }), inputsOnly);
    validateDocumentDerivedData(calculation.definitionSnapshot, owner.definition, budget);
    if (source.refreshPolicy === "onSourceChange"
      && (calculation.sourceRevision !== source.revision || calculation.locale !== locale)) {
      throw new TypeError("Automatic Pivot calculation is stale.");
    }
    // Equal revisions identify the same source metadata. Older manual captures
    // may describe a historical range or table schema and must stay untouched.
    if (calculation.sourceRevision === source.revision) {
      validateDocumentDerivedData(calculation.sourceSnapshot.source, source, budget);
    }
    calculations[id] = calculation;
  }
  return ownData(calculations);
}
