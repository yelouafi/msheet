import {planDocumentCellRecords} from "./features/document-cell-records";
import {decodeAutomaticRows} from "./automatic-row-heights";
import {readEnvironmentNumeric} from "./formula-environment";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { ownData, type Immutable } from "./internal/owned-data";
import type { WorkbookState, CalculatedCell, FormulaEvaluationInput } from "./model/workbook";
import type { CellStore } from "./internal/cell-store";
import { formulaLimitLedger, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import { CALCULATION_SEMANTICS_VERSION } from "./model/calculation-semantics";
import { readDocumentRecord } from "./model/document-record";
import { decodeDocumentEvaluation } from "./model/document-evaluation";
import { planDocumentCalculatedCells } from "./features/document-calculated-cells";
import { planDocumentFormulaEvaluations } from "./features/document-formula-evaluations";
import { decodeDocumentFilteredRows } from "./features/document-filtered-rows";
import { reconstructDocumentPivots } from "./reconstruct-document-pivots";
import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import { planDocumentFormulaCalculation } from "./prepare-document-formula-calculation";
import { planWorkbookCandidate } from "./prepare-workbook-candidate";
import { advanceDisagreeingManualRevisions, countChangedPivots, withholdInconsistentAutomaticPivots } from "./reconstruct-document-pivot-agreement";
import { compareDocumentResultAgreement, countChangedFilterRows } from "./features/document-result-agreement";
import { LOAD_REPORT_SAMPLE_LIMIT, createLoadReport, describeLoadDisagreement, type WorkbookLoadReport, type WorkbookResultAgreement } from "./load-report";
import { validateDocumentPivotConsumers } from "./features/document-pivot-consumers";
import { restoreDocumentIdentities } from "./restore-document-identities";

/** Reconstruct the complete calculation privately from validated authored owners
 * and untrusted logical results. This does not authorize the authored document,
 * construct a runtime or publish a version.
 *
 * One pipeline serves both agreement modes, shaped like a workbook import:
 * calculate every formula from the authored cells (saved evaluation records and
 * spill claims are retained inputs), settle Pivot refreshes and filter
 * visibility against that calculation (saved Pivot results and filtered rows
 * seed the loop as they seed a live command), then compare the outcome with the
 * saved results and report what differs. "recompute" returns the recomputed
 * workbook; "strict" returns it only when the report is all zero. Structural
 * decoding failures and workbooks whose filters or Pivots never settle are
 * refused in both modes. With inputsOnly, validated replay metadata replaces
 * saved results: no calculated values/Pivot outputs are decoded or compared. */
export function reconstructDocumentResults(...args: Parameters<typeof planReconstructDocumentResults>) {
  return runPivotCalculationPlan(planReconstructDocumentResults(...args));
}

/** The same reconstruction as a resumable plan. It yields between catalogs and
 * worksheets and through formula replay; a host that stops resuming it
 * publishes nothing. */
export function* planReconstructDocumentResults(authored: Immutable<Pick<WorkbookState, "document"> &
  (Pick<WorkbookState, "identities"> | {nextBorderOrder: number})>, input: unknown,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget,
  agreement: WorkbookResultAgreement = "strict", inputsOnly = false, onProgress?: (phase: string) => void):
  PivotCalculationPlan<{status: "rejected"; code: string; message: string} | {status: "unchanged"} | {status: "prepared"; state: Immutable<WorkbookState>; report: WorkbookLoadReport}> {
  const data = readDocumentRecord(input, ["evaluation", "formulaEvaluations", inputsOnly ? "spillClaims" : "cells", "pivots", "filteredRows", "automaticRows"]);
  const {calculationSemantics: savedSemantics, ...evaluation} = decodeDocumentEvaluation(data.evaluation), document = authored.document, ids = Object.keys(document.sheets);
  function catalog(input: unknown) {
    if (!input || typeof input !== "object" || Array.isArray(input)
      || ![null, Object.prototype].includes(Object.getPrototypeOf(input))) throw new TypeError("Invalid document result sheet catalog.");
    const fields = Object.getOwnPropertyDescriptors(input), keys = Reflect.ownKeys(fields);
    budget.charge("maxMaterializedCells", keys.length);
    if (keys.length !== ids.length) throw new TypeError("Document results must cover every sheet.");
    for (const key of keys) if (typeof key !== "string" || !Object.hasOwn(document.sheets, key) || !("value" in fields[key])) throw new TypeError("Invalid document result sheet.");
    return fields;
  }
  const savedCells = catalog(inputsOnly ? data.spillClaims : data.cells), savedEvaluations = catalog(data.formulaEvaluations);
  const cells: Record<string, CellStore<CalculatedCell>> = Object.create(null);
  const replayClaims: Record<string, CellStore<{height: number; width: number}>> = Object.create(null);
  const formulaEvaluations: Record<string, CellStore<FormulaEvaluationInput>> = Object.create(null);
  yield;
  for (const id of ids) {
    yield;
    const sheet = document.sheets[id], grid = {rows: sheet.gridRows, cols: sheet.gridCols};
    if (inputsOnly) {
      replayClaims[id] = yield* planDocumentCellRecords(savedCells[id].value, grid, input => {
        const claim = readDocumentRecord(input, ["height", "width"]);
        if (![claim.height, claim.width].every(value => typeof value === "number" && Number.isSafeInteger(value) && value > 0))
          throw new TypeError("Invalid spill claim dimensions.");
        return {height: claim.height as number, width: claim.width as number};
      }, budget);
      cells[id] = null;
    } else cells[id] = yield* planDocumentCalculatedCells(savedCells[id].value, grid, limits, budget, {topology: "claims"});
    formulaEvaluations[id] = yield* planDocumentFormulaEvaluations(savedEvaluations[id].value, sheet.cells, grid, budget);
  }
  const filteredRows = decodeDocumentFilteredRows(data.filteredRows, document.sheets, budget);
  const {pivots, generated, disagreeing} = reconstructDocumentPivots({results: data.pivots, owners: document.pivotTables, sources: document.pivotSources,
    sheets: document.sheets, tables: document.tables, locale: document.settings.locale}, budget, readEnvironmentNumeric(registry), inputsOnly);
  validateDocumentPivotConsumers(document.namedRanges, document.sheets, document.pivotTables, pivots, budget);
  const identities = "identities" in authored ? authored.identities
    : restoreDocumentIdentities(document, pivots, authored.nextBorderOrder, budget);
  const automaticRows = decodeAutomaticRows(data.automaticRows, document.sheets, budget);
  const saved = ownData({document, identities, evaluation, ...(automaticRows.length ? {automaticRows} : {}), calculation: {tableDefinitions: document.tables, cells, formulaEvaluations,
    programs: {}, dependencies: {}, readIndex: {}, volatileFormulas: {}, spillAnchors: {}, filteredRows, pivots, generated}});
  onProgress?.("formulaCalculation"); yield;
  const calculated = yield* planDocumentFormulaCalculation(saved, registry, limits, budget, saved.calculation.formulaEvaluations, inputsOnly ? replayClaims : undefined);
  if (calculated.status !== "prepared") return calculated;
  // The saved state is the base of the settle loop, as a published version is the base of a command:
  // a saved result whose inputs are unchanged is kept, anything else is derived again.
  // Replay has no saved cells. Compare automatic captures with the first
  // recalculation so absent caches do not manufacture source revision changes.
  const base = inputsOnly ? ownData({...saved, calculation: {...saved.calculation, cells: calculated.state.calculation.cells}}) : saved;
  const settled = yield* planWorkbookCandidate(withholdInconsistentAutomaticPivots(base, budget), ownData(calculated.state),
    registry, limits, new Date(evaluation.time), budget, {}, {replaySeeds: true});
  if (settled.status !== "prepared") return settled;
  const state = advanceDisagreeingManualRevisions(ownData(settled.state), budget);

  onProgress?.("reconstructResults"); yield;
  const ledger = formulaLimitLedger(budget);
  let changedCells = 0, changedFilterRows = 0;
  const samples: WorkbookLoadReport["samples"][number][] = [];
  for (const id of state.document.sheetOrder) {
    yield;
    const compared = inputsOnly ? {changed: 0, samples: []} : compareDocumentResultAgreement(saved.calculation.cells[id] ?? null,
      state.calculation.cells[id] ?? null, budget, LOAD_REPORT_SAMPLE_LIMIT);
    changedCells += compared.changed;
    // One sample per address, row-major; a resource error outranks a changed value at the same address.
    const found = new Map<string, WorkbookLoadReport["samples"][number]>();
    for (const sample of compared.samples) found.set(`${sample.row},${sample.col}`, {sheetId: id, ...sample, reason: "changed"});
    for (const address of ledger?.addresses(id).slice(0, LOAD_REPORT_SAMPLE_LIMIT) ?? []) found.set(`${address.row},${address.col}`, {sheetId: id, ...address, reason: "resourceLimit"});
    for (const sample of [...found.values()].sort((a, b) => a.row - b.row || a.col - b.col))
      if (samples.length < LOAD_REPORT_SAMPLE_LIMIT) samples.push(sample);
    if (!inputsOnly) changedFilterRows += countChangedFilterRows(saved.calculation.filteredRows[id], state.calculation.filteredRows[id], budget);
  }
  const report = createLoadReport({...(inputsOnly ? {resultsCompared: false as const} : {}), changedCells, changedFilterRows, changedPivots: inputsOnly ? 0 : countChangedPivots(saved, state, budget, disagreeing),
    droppedClaimCells: calculated.droppedClaimCells, resourceErrors: ledger?.count() ?? 0, samples,
    semanticsChanged: savedSemantics !== CALCULATION_SEMANTICS_VERSION, savedSemantics});
  const disagreement = inputsOnly ? null : describeLoadDisagreement(report);
  if (agreement === "strict" && disagreement) throw new TypeError(disagreement);
  return {status: "prepared" as const, state, report};
}
