import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculatedPivot } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord } from "../model/document-record";
import { validateDocumentDerivedData } from "../model/document-derived-data";
import { decodeDocumentPivotDefinition } from "./document-pivot-definition";
import { decodeDocumentPivotSnapshot } from "./document-pivot-snapshot";
import { preparePivotCalculation } from "./pivot-calculation";

const fields = {definition: true, fields: true, result: true, sourceMembers: true,
  definitionSnapshot: true, locale: true, sourceRevision: true, resultRevision: true, sourceSnapshot: true, layout: true} satisfies Record<keyof CalculatedPivot, true>;

/** Recompute from retained inputs, then require the saved output to agree.
 * Current worksheet cells and workbook locale never participate. Owner-definition
 * agreement and placement remain whole-document checks. The result is always the
 * recomputed output; with `onDisagreement` a saved output that differs from it is
 * reported there (once) instead of rejected, which is how loading counts it. */
export function decodeDocumentCalculatedPivot(input: unknown,
  source: {readonly id: string; readonly revision: number}, budget: CalculationBudget, numericBackend: NumericBackend = numberBackend,
  onDisagreement?: () => void, inputsOnly = false): Immutable<CalculatedPivot> {
  const value = readDocumentRecord(input, inputsOnly ? ["definitionSnapshot", "locale", "sourceRevision", "resultRevision", "sourceSnapshot"] : Object.keys(fields));
  const revision = (input: unknown) => {
    if (typeof input !== "number" || !Number.isSafeInteger(input) || input < 1) throw new TypeError("Invalid retained Pivot revision.");
    return input;
  };
  const sourceRevision = revision(value.sourceRevision), resultRevision = revision(value.resultRevision);
  const sourceSnapshot = decodeDocumentPivotSnapshot(value.sourceSnapshot, budget);
  if (sourceSnapshot.source.id !== source.id || sourceSnapshot.source.revision !== sourceRevision
    || sourceRevision > revision(source.revision)) throw new TypeError("Retained Pivot source identity or revision disagrees with its owner.");
  try {
    if (typeof value.locale !== "string" || !value.locale || Intl.getCanonicalLocales(value.locale)[0] !== value.locale)
      throw new TypeError("Invalid retained Pivot locale.");
  } catch (error) {
    if (error instanceof RangeError) throw new TypeError("Invalid retained Pivot locale.");
    throw error;
  }
  const definitionSnapshot = decodeDocumentPivotDefinition(value.definitionSnapshot, budget, numericBackend);
  const reconstructed = preparePivotCalculation({source: sourceSnapshot, definition: definitionSnapshot, locale: value.locale, budget, numericBackend});
  if (!inputsOnly) for (const key of ["definition", "fields", "result", "sourceMembers", "layout"] as const) {
    try { validateDocumentDerivedData(value[key], reconstructed[key], budget); }
    catch (error) {
      if (!onDisagreement || !(error instanceof TypeError)) throw error;
      onDisagreement(); break;
    }
  }
  return ownData({...reconstructed, sourceRevision, resultRevision});
}
