import {decodeAutomaticRows} from "./automatic-row-heights";
import {readEnvironmentNumeric} from "./formula-environment";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { CellRange } from "@msheet/core/types";
import { ownData, type Immutable } from "./internal/owned-data";
import type { WorkbookState, CalculatedCell, FormulaEvaluationInput } from "./model/workbook";
import type { CellStore } from "./internal/cell-store";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import { readDocumentRecord } from "./model/document-record";
import { decodeDocumentEvaluation } from "./model/document-evaluation";
import { prepareDocumentCalculatedCells } from "./features/document-calculated-cells";
import { decodeDocumentFormulaEvaluations } from "./features/document-formula-evaluations";
import { decodeDocumentFilteredRows } from "./features/document-filtered-rows";
import { validateDocumentCellOwnership } from "./features/document-cell-ownership";
import { reconstructDocumentPivots } from "./reconstruct-document-pivots";
import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import { planReconstructDocumentFormulas } from "./reconstruct-document-formulas";
import { planReconstructDocumentVisibility } from "./reconstruct-document-visibility";
import { validateDocumentPivotConsumers } from "./features/document-pivot-consumers";
import { restoreDocumentIdentities } from "./restore-document-identities";

/** Reconstruct the complete calculation privately from validated authored owners
 * and untrusted logical results. This does not authorize the authored document,
 * construct a runtime or publish a version. Loading restores identity cursors
 * only after historical Pivot captures have been independently validated. */
export function reconstructDocumentResults(...args: Parameters<typeof planReconstructDocumentResults>) {
  return runPivotCalculationPlan(planReconstructDocumentResults(...args));
}

/** The same reconstruction as a resumable plan. It yields between catalogs and
 * worksheets and through formula replay; a host that stops resuming it
 * publishes nothing. */
export function* planReconstructDocumentResults(authored: Immutable<Pick<WorkbookState, "document"> &
  (Pick<WorkbookState, "identities"> | {nextBorderOrder: number})>, input: unknown,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget):
  PivotCalculationPlan<{status: "rejected"; code: string; message: string} | {status: "unchanged"} | {status: "prepared"; state: Immutable<WorkbookState>}> {
  const data = readDocumentRecord(input, ["evaluation", "formulaEvaluations", "cells", "pivots", "filteredRows", "automaticRows"]);
  const evaluation = decodeDocumentEvaluation(data.evaluation), document = authored.document, ids = Object.keys(document.sheets);
  function catalog(input: unknown) {
    if (!input || typeof input !== "object" || Array.isArray(input)
      || ![null, Object.prototype].includes(Object.getPrototypeOf(input))) throw new TypeError("Invalid document result sheet catalog.");
    const fields = Object.getOwnPropertyDescriptors(input), keys = Reflect.ownKeys(fields);
    budget.charge("maxMaterializedCells", keys.length);
    if (keys.length !== ids.length) throw new TypeError("Document results must cover every sheet.");
    for (const key of keys) if (typeof key !== "string" || !Object.hasOwn(document.sheets, key) || !("value" in fields[key])) throw new TypeError("Invalid document result sheet.");
    return fields;
  }
  const savedCells = catalog(data.cells), savedEvaluations = catalog(data.formulaEvaluations);
  const cells: Record<string, CellStore<CalculatedCell>> = Object.create(null);
  const formulaEvaluations: Record<string, CellStore<FormulaEvaluationInput>> = Object.create(null);
  const blockers: Record<string, Immutable<CellRange>[]> = Object.create(null);
  yield;
  for (const id of ids) {
    yield;
    const sheet = document.sheets[id], grid = {rows: sheet.gridRows, cols: sheet.gridCols};
    cells[id] = prepareDocumentCalculatedCells(savedCells[id].value, grid, limits, budget);
    formulaEvaluations[id] = decodeDocumentFormulaEvaluations(savedEvaluations[id].value, sheet.cells, grid, budget);
    blockers[id] = Object.values(sheet.merges);
    budget.charge("maxMaterializedCells", blockers[id].length);
  }
  const filteredRows = decodeDocumentFilteredRows(data.filteredRows, document.sheets, budget);
  const {pivots, generated} = reconstructDocumentPivots({results: data.pivots, owners: document.pivotTables, sources: document.pivotSources,
    sheets: document.sheets, calculatedCells: cells, tables: document.tables, locale: document.settings.locale}, budget, readEnvironmentNumeric(registry));
  validateDocumentPivotConsumers(document.namedRanges, document.sheets, document.pivotTables, pivots, budget);
  for (const table of Object.values(document.tables)) {
    budget.charge("maxMaterializedCells", 1); blockers[table.sheetId].push(table.range);
  }
  for (const [id, sheet] of Object.entries(generated)) for (const region of sheet.regions) {
    budget.charge("maxMaterializedCells", 1); blockers[id].push(region.range);
  }
  for (const id of ids) {
    yield;
    validateDocumentCellOwnership({authored: document.sheets[id].cells, calculated: cells[id], blockedSpillRanges: blockers[id]}, budget);
  }
  const identities = "identities" in authored ? authored.identities
    : restoreDocumentIdentities(document, pivots, authored.nextBorderOrder, budget);
  const automaticRows = decodeAutomaticRows(data.automaticRows, document.sheets, budget);
  const candidate = ownData({document, identities, evaluation, ...(automaticRows.length ? {automaticRows} : {}), calculation: {tableDefinitions: document.tables, cells, formulaEvaluations,
    programs: {}, dependencies: {}, readIndex: {}, volatileFormulas: {}, spillAnchors: {}, filteredRows, pivots, generated}});
  const replay = yield* planReconstructDocumentFormulas(candidate, registry, limits, budget);
  if (replay.status !== "prepared") return replay;
  const verifiedVisibility = yield* planReconstructDocumentVisibility(replay.state, registry, limits, budget);
  return {status: "prepared" as const, state: ownData({...replay.state, calculation: {...replay.state.calculation, filteredRows: verifiedVisibility}})};
}
