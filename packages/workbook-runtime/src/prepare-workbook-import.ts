import {runPivotCalculationPlan} from "./internal/pivot-calculation-plan";
import {readEnvironmentNumeric} from "./formula-environment";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {ownData} from "./internal/owned-data";
import {CalculationLimitError, createLoadBudget, isolatedComputationBudget, type CalculationLimits} from "./model/calculation-limits";
import {readDocumentRecord} from "./model/document-record";
import {decodeImportEvaluation} from "./model/document-evaluation";
import {planDecodeDocumentAuthored} from "./decode-document-authored";
import {decodeDocumentPivotCalculations} from "./features/document-pivot-calculations";
import {decodeDocumentPivotSnapshot} from "./features/document-pivot-snapshot";
import {preparePivotCalculation} from "./features/pivot-calculation";
import {restoreDocumentIdentities} from "./restore-document-identities";
import {planDocumentFormulaCalculation} from "./prepare-document-formula-calculation";
import {planSettledPivotRefresh} from "./prepare-settled-pivot-refresh";
import {planWorkbookCandidate} from "./prepare-workbook-candidate";
import {planExportWorkbookDocument} from "./export-workbook-document";
import {planReconstructDocumentResults} from "./reconstruct-document-results";

/** Private import transaction. Authored owners and retained Pivot captures are
 * validated; formula caches are deliberately absent from this input contract.
 * An explicit reconcileTables identity list captures existing worksheet content
 * as table overrides before validation; it is not a persisted loader option.
 * The caller supplies an explicit evaluation stamp. Nothing publishes until
 * the freshly calculated result passes the strict native reconstruction checks. */
export function* planWorkbookImport(input: unknown, registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, onProgress?: (phase: string) => void) {
  const budget = createLoadBudget(limits);
  try {
    const value = readDocumentRecord(input, ["authored", "retainedPivots", "capturedPivotSources", "rebuildPivots", "reconcileTables", "evaluation"]);
    const {time, randomSeed} = decodeImportEvaluation(value.evaluation);
    const evaluation = {time, randomSeed};
    onProgress?.("decodeAuthored"); yield;
    const {document, nextBorderOrder} = yield* planDecodeDocumentAuthored(value.authored, budget, readEnvironmentNumeric(registry), value.reconcileTables);
    const rebuildInput = value.rebuildPivots === undefined ? [] : value.rebuildPivots;
    if (!Array.isArray(rebuildInput)) throw new TypeError("Invalid import Pivot rebuild list.");
    budget.charge("maxMaterializedCells", rebuildInput.length);
    const rebuildPivots: string[] = [], seen = new Set<string>();
    for (let index = 0; index < rebuildInput.length; index++) {
      const field = Object.getOwnPropertyDescriptor(rebuildInput, String(index));
      if (!field || !("value" in field) || typeof field.value !== "string" || !Object.hasOwn(document.pivotTables, field.value) || seen.has(field.value))
        throw new TypeError("Invalid import Pivot rebuild identity.");
      rebuildPivots.push(field.value); seen.add(field.value);
    }
    const retainedOwners = Object.fromEntries(Object.entries(document.pivotTables).filter(([id]) => !seen.has(id)));
    const retained = {...readDocumentRecord(value.retainedPivots, Object.keys(retainedOwners))};
    const captures = readDocumentRecord(value.capturedPivotSources === undefined ? {} : value.capturedPivotSources, Object.keys(retainedOwners));
    budget.charge("maxMaterializedCells", Object.keys(retained).length + Object.keys(captures).length);
    for (const [id, capture] of Object.entries(captures)) {
      if (Object.hasOwn(retained, id)) throw new TypeError("Imported Pivot has both retained results and captured source inputs.");
      const source = decodeDocumentPivotSnapshot(capture, budget);
      retained[id] = {...preparePivotCalculation({source, definition: retainedOwners[id].definition,
        locale: document.settings.locale, budget: isolatedComputationBudget(budget), numericBackend: readEnvironmentNumeric(registry)}),
        sourceRevision: source.source.revision, resultRevision: 1};
    }
    const pivots = decodeDocumentPivotCalculations(retained, retainedOwners, document.pivotSources, document.settings.locale, budget, readEnvironmentNumeric(registry));
    const identities = restoreDocumentIdentities(document, pivots, nextBorderOrder, budget);
    const emptyBySheet = Object.fromEntries(Object.keys(document.sheets).map(id => [id, {}]));
    const candidate = ownData({document, identities, evaluation, calculation: {tableDefinitions: document.tables,
      cells: {}, programs: {}, dependencies: {}, readIndex: {}, volatileFormulas: {}, spillAnchors: {}, formulaEvaluations: {},
      filteredRows: emptyBySheet, pivots, generated: {}}});
    onProgress?.("formulaCalculation"); yield;
    const calculated = yield* planDocumentFormulaCalculation(candidate, registry, limits, budget);
    if (calculated.status !== "prepared") return calculated;
    const initialized = yield* planSettledPivotRefresh(candidate, ownData(calculated.state), rebuildPivots, registry, limits, new Date(evaluation.time), budget);
    if (initialized.status !== "prepared") return initialized;
    const settled = yield* planWorkbookCandidate(candidate, ownData(initialized.state), registry, limits, new Date(evaluation.time), budget);
    if (settled.status !== "prepared") return settled;
    const state = ownData(settled.state);
    onProgress?.("exportDocument"); yield;
    const exported = yield* planExportWorkbookDocument(state, budget);
    onProgress?.("reconstructResults"); yield;
    return yield* planReconstructDocumentResults({document: state.document, identities: state.identities}, exported.results, registry, limits, budget, "strict", false, onProgress);
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected" as const, code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return {status: "rejected" as const, code: "invalidDocument", message: error.message};
    throw error;
  }
}

export function prepareWorkbookImport(...args: Parameters<typeof planWorkbookImport>) {
  return runPivotCalculationPlan(planWorkbookImport(...args));
}
