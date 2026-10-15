import {createDocumentFormulaFeed, releaseDocumentFormulaFeed} from "./internal/document-formula-feed";
import type {StoredValue} from "./model/value";
import {UniformCellCodec} from "./internal/uniform-cell-codec";
import {PackedCellCodec} from "./internal/packed-cell-codec";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import {isValidSpillClaim, spillRectsOverlap} from "./features/spill-claims";
import { ownData, type Immutable } from "./internal/owned-data";
import {CellStoreBuilder} from "./internal/cell-store-builder";
import { readStoredCell, readStoredCellFields, storedCellFieldsInRange, type CellStore } from "./internal/cell-store";
import type { CalculatedCell, FormulaEvaluationInput, WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import { planCalculatedState } from "./prepare-calculated-state";
import {runPivotCalculationPlan} from "./internal/pivot-calculation-plan";

/** Private calculation stage over already validated authored owners and Pivot
 * captures. Supplied evaluation records replay native calculations exactly;
 * absent records calculate from the candidate's explicit evaluation stamp.
 * This does not validate saved results or authorize runtime publication. */
export function prepareDocumentFormulaCalculation(...args: Parameters<typeof planDocumentFormulaCalculation>) {
  return runPivotCalculationPlan(planDocumentFormulaCalculation(...args));
}

export function* planDocumentFormulaCalculation(candidate: Immutable<WorkbookState>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget,
  replayEvaluations?: Readonly<Record<string, CellStore<FormulaEvaluationInput>>>, replayClaims?: SpillClaims) {
  const coordinates: Record<string, CellStore<true>> = Object.create(null);
  const literalCells: Record<string, CellStore<CalculatedCell>> = Object.create(null);
  let work = 0;
  for (const [id, sheet] of Object.entries(candidate.document.sheets)) {
    const formulas = new CellStoreBuilder<true>(new UniformCellCodec<true>());
    const literals = new CellStoreBuilder<CalculatedCell>(new PackedCellCodec<CalculatedCell>());
    for (const [row, col, read] of storedCellFieldsInRange(sheet.cells, 0, 0, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER)) {
      budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
      if (++work % 128 === 0) yield;
      // Annotation/format-only cells need no literal cache. Preserve their
      // sparse representation while still rebuilding every nonempty literal
      // value required by formulas authored after this document is loaded.
      const kind = read(["content", "kind"]);
      if (kind === "literal" && read(["content", "value"]) === null) {
        budget.charge("maxCellReads", 1);
        if (!readStoredCell(candidate.calculation.cells[id] ?? null, row, col).present) continue;
      }
      // Seed independently from authored values. Only formulas need compilation
      // and dependency preparation; saved result agreement is checked later.
      if (kind === "literal") {
        const field = (...path: string[]) => read(["content", "value", ...path]);
        const valueKind = field("kind");
        const value = valueKind === "number" ? {kind: "number" as const, value: field("value") as number}
          : valueKind === "error" ? {kind: "error" as const, type: field("type"),
            ...(field("message") === undefined ? {} : {message: field("message")})}
          : field();
        literals.add(row, col, {value: value as StoredValue});
      }
      else formulas.add(row, col, true);
    }
    coordinates[id] = yield* formulas.planFinish();
    literalCells[id] = yield* literals.planFinish();
  }
  const {claims, droppedClaimCells} = yield* planSavedSpillClaims(candidate, limits, budget, replayClaims);
  const empty = ownData({...candidate, calculation: {...candidate.calculation, cells: literalCells, programs: {}, dependencies: {},
    readIndex: {}, volatileFormulas: {}, spillAnchors: claims, formulaEvaluations: {}}});
  const feed = createDocumentFormulaFeed(empty.document.sheets, empty.calculation.cells, coordinates);
  try {
    const prepared = yield* planCalculatedState(empty, {}, registry, limits, new Date(candidate.evaluation.time), budget, false,
      {replayEvaluations, documentFormulaFeed: feed});
    return prepared.status === "prepared" ? {...prepared, droppedClaimCells} : prepared;
  } finally {releaseDocumentFormulaFeed(feed);}
}

type SpillClaims = Record<string, CellStore<{readonly height: number; readonly width: number}>>;

/** The spills a candidate's saved results show are the claims that the
 * recalculation ranks colliding spills by (see claimWinner in spill-claims.ts);
 * everything else of the saved results is only compared afterwards. A claim
 * must sit on an authored formula. Saved results are untrusted, so a claim that
 * leaves its worksheet, exceeds the array limit or overlaps another claim is
 * dropped (it then holds nothing) and its area is reported; the survivors are
 * disjoint, so which spill a cell is held by never depends on iteration order.
 * Claims of a workbook that is not loaded from a file never conflict. */
export function* planSavedSpillClaims(candidate: Immutable<WorkbookState>, limits: CalculationLimits, budget: CalculationBudget, replayClaims?: SpillClaims):
  Generator<void, {readonly claims: SpillClaims; readonly droppedClaimCells: number}, unknown> {
  type Claim = {sheetId: string; row: number; col: number; height: number; width: number};
  const claimed: Claim[] = [], dropped = new Set<Claim>();
  let work = 0;
  for (const [id, sheet] of Object.entries(candidate.document.sheets)) {
    for (const [row, col, read] of storedCellFieldsInRange<unknown>(replayClaims ? replayClaims[id] ?? null : candidate.calculation.cells[id] ?? null, 0, 0, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER)) {
      budget.charge("maxCellReads", 1);
      if (++work % 128 === 0) yield;
      if (!replayClaims && read(["spill", "kind"]) !== "anchor") continue;
      const authored = readStoredCellFields(sheet.cells, row, col);
      if (authored?.(["content", "kind"]) !== "formula") {
        if (replayClaims) throw new TypeError("Spill claim has no authored formula owner.");
        continue;
      }
      const claim = {sheetId: id, row, col, height: read(replayClaims ? ["height"] : ["spill", "height"]) as number, width: read(replayClaims ? ["width"] : ["spill", "width"]) as number};
      claimed.push(claim);
      if (!isValidSpillClaim(claim, sheet.gridRows, sheet.gridCols, limits.maxArrayCells)) dropped.add(claim);
    }
  }
  // Overlap is decided between rectangles, never by walking their cells: a saved claim can be as large as
  // the worksheet, and an invalid claim still contests the cells it names. Claims are swept by top row
  // against those still open, so honest (disjoint) claims cost one comparison per open neighbour.
  const bySheet = new Map<string, Claim[]>();
  for (const claim of claimed) {
    const list = bySheet.get(claim.sheetId);
    if (list) list.push(claim); else bySheet.set(claim.sheetId, [claim]);
  }
  for (const list of bySheet.values()) {
    list.sort((a, b) => a.row - b.row || a.col - b.col);
    let open: Claim[] = [];
    for (const claim of list) {
      open = open.filter(other => other.row + other.height > claim.row);
      for (const other of open) {
        budget.charge("maxDependencyEdges", 1);
        if (++work % 128 === 0) yield;
        if (spillRectsOverlap(other, claim)) { dropped.add(claim); dropped.add(other); }
      }
      open.push(claim);
    }
  }
  const held: Record<string, CellStoreBuilder<{readonly height: number; readonly width: number}>> = Object.create(null);
  for (const id of Object.keys(candidate.document.sheets)) held[id] = new CellStoreBuilder();
  let droppedClaimCells = 0;
  for (const claim of claimed) {
    if (dropped.has(claim)) droppedClaimCells = Math.min(Number.MAX_SAFE_INTEGER, droppedClaimCells + claim.height * claim.width);
    else held[claim.sheetId].add(claim.row, claim.col, {height: claim.height, width: claim.width});
  }
  const claims: SpillClaims = Object.create(null);
  for (const [id, builder] of Object.entries(held)) claims[id] = yield* builder.planFinish();
  return {claims, droppedClaimCells};
}
