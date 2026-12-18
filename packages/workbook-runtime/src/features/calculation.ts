import {cancelsAtFormulaRoot} from "@msheet/formula/near-zero";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {MAX_ROWS, MAX_COLS, isCellCoordinate} from "@msheet/core/cell-address";
import {LocationCodec, type LocationKey} from "../internal/location-codec";
import {captureNumericDependencyBatch, dependencyMetadata, reuseNumericDependencyTrace, type TraceToken} from "../internal/dependency-trace";
import {readDependencyTrace} from "../internal/dependency-cell-codec";
import {NumericDependencyProjection} from "../internal/numeric-dependency-projection";
import {documentFormulaSources, documentFormulas, type DocumentFormulaFeed} from "../internal/document-formula-feed";
import {StoredProgramCodec, createProgramMaterializer, evaluateStoredScalarAt, readStoredDirectReferencesAt, evaluateStoredScalarProgram, readStoredProgramReferences, type StoredFormulaProgram} from "../internal/stored-formula-program";
import {FormulaProgramCompiler} from "../internal/formula-program-compiler";
import {UniformCellCodec} from "../internal/uniform-cell-codec";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {InitialCalculatedProjection, type CalculatedProjection} from "../internal/initial-calculated-projection";
import {calculatedScalarFields, equalScalarFields, scalarDomainValue} from "../internal/calculated-scalar-fields";
import { createNameFormulaReader } from "./name-formula-reader";
import { createPivotDataResolver } from "./pivot-data-resolver";
import type { AuthoredPivot, CalculatedPivot } from "../model/workbook";
import type { AuthoredName as NamedRange } from "../model/workbook";
import { createEvaluationRandom } from "../internal/evaluation-random";
import { isWorksheetOutlineIndexHidden } from "@msheet/core/worksheet-outline";
import type { WorksheetOutlineGroup } from "@msheet/core/types";
import { InitialReadIndexBuilder, ReadIndexEditor, type ReadIndex } from "../internal/read-index";
import { createDirtyFormulaSelection } from "./dirty-formulas";
import {planInitialLiteralProjection} from "./literal-projection";
import { CalculationReads } from "./calculation-reads";
import { FormulaEvaluationEditor } from "./formula-evaluation-editor";
import type { CalculationDependencies } from "../model/calculation-dependencies";
import { expandNameDependencies } from "./name-dependencies";
import type { EvalContext } from "@msheet/formula/eval-context";
import { getNamedRangeStorageKey, getNamedRangeScope } from "@msheet/core/named-ranges";
import { resolveStoredName } from "./names";
import type { CellValue, MergeRegion, SpreadsheetTable } from "@msheet/core/types";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import {readEnvironmentNumeric} from "../formula-environment";
import { evaluateReferenceResult, evaluate, evaluateFormulaRootResult } from "@msheet/formula/evaluator";
import type { ASTNode, StructuredReferenceNode } from "@msheet/formula/ast";
import { tokenize } from "@msheet/formula/tokenizer";
import { formulaValue, formulaResult, createReferenceValue, createDeferredReferenceValue, markBlankTail, type FormulaReferenceBounds, isArrayLikeValue, isReferenceValue, isMultiAreaReferenceValue } from "@msheet/formula/reference-value";
import type { FormulaResult, FormulaEvaluationResult } from "@msheet/formula/reference-value";
import { resolveStructuredReferenceBounds, getFormulaExpression, parse, type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { CellEditor, readStoredCell, readUnobservedStoredCell, readStoredCellFields, hasStoredCell, storedCells, storedCellCoordinatesInRange, type CellChange, type CellStore } from "../internal/cell-store";
import { ownData, type Immutable } from "../internal/owned-data";
import { detachData } from "../internal/detach-data";
import { equalData } from "../internal/equal-data";
import type { AuthoredCell, CalculatedCell, WorkbookSettings, FormulaEvaluationInput } from "../model/workbook";
import { planFormulaOrder } from "./formula-order";
import { CalculationLimitError, type CalculationLimits, type CalculationBudget, type CumulativeCalculationLimit, isolateFormula, beginFormulaComputation, formulaLimitLedger, isScopedBudget } from "../model/calculation-limits";
import { restoreValue, storeValue } from "../model/value";
import { storeFormulaScalarFields } from "../model/formula-value";
import {documentValueFromFields} from "../model/document-value";
import { doBoundsIntersect, isCoordInBounds, normalizeBounds } from "@msheet/core/bounds";
import type { GeneratedCell, GeneratedSheet } from "../model/generated-sheet";
import { collapseSpillMembers, createSpillClaims, scanSpillRivals, spillCells, spillHasAuthoredObstruction, spillWithinArrayLimit, type Location } from "./spill-claims";

export interface CalculationSheet {
  readonly rowGroups?: readonly Immutable<WorksheetOutlineGroup>[];
  readonly hiddenRows?: Readonly<Record<number, boolean>>;
  readonly name: string;
  readonly cells: CellStore<AuthoredCell>;
  readonly merges: Readonly<Record<string, Immutable<MergeRegion>>>;
}

/** First pass whose cycle diagnoses are frozen (see the tie-break in planCalculation). */
const FREEZE_CYCLES_FROM_PASS = 2;


/** Derive dirty formula projections from committed read dependencies. The
 * persistent reverse index is updated with trace deltas; all work remains discardable. */
export function* planCalculation(input: {
  readonly pivots?: Readonly<Record<string, Immutable<AuthoredPivot>>>;
  readonly pivotResults?: Readonly<Record<string, Immutable<CalculatedPivot>>>;
  readonly pivotDataChanged?: boolean;
  readonly evaluation?: Immutable<FormulaEvaluationInput>;
  readonly replayEvaluations?: Readonly<Record<string, CellStore<FormulaEvaluationInput>>>;
  readonly previousEvaluations?: Readonly<Record<string, CellStore<FormulaEvaluationInput>>>;
  readonly sheets: Readonly<Record<string, CalculationSheet>>;
  readonly names: Readonly<Record<string, Immutable<NamedRange>>>;
  readonly tables?: Readonly<Record<string, Immutable<SpreadsheetTable>>>;
  readonly previousTables?: Readonly<Record<string, Immutable<SpreadsheetTable>>>;
  readonly filteredRows?: Readonly<Record<string, Readonly<Record<number, boolean>>>>;
  readonly filterMode?: Readonly<Record<string, boolean>>;
  readonly visibilityChanged?: boolean;
  readonly previousCells: Readonly<Record<string, CellStore<CalculatedCell>>>;
  readonly previousVolatileFormulas: Readonly<Record<string, CellStore<true>>>;
  readonly previousSpillAnchors: Readonly<Record<string, CellStore<{ readonly height: number; readonly width: number }>>>;
  /** The spills that hold their cells in the version being replaced (see claimWinner in spill-claims.ts). They default to
   * the previous version's spills; a command that moves anchors supplies them at their new places. */
  readonly claims?: Readonly<Record<string, CellStore<{ readonly height: number; readonly width: number }>>>;
  /** What a placement command (paste, fill, move target) wrote: an anchor whose formula it changed is a
   * newcomer and holds nothing. Typed writes, automatic reference rewrites and formatting keep claims. */
  readonly placed?: Readonly<Record<string, Iterable<CellChange<AuthoredCell>>>>;
  readonly previousReadIndex: ReadIndex;
  readonly previousDependencies: Readonly<Record<string, CellStore<CalculationDependencies>>>;
  readonly previousPrograms: Readonly<Record<string, CellStore<StoredFormulaProgram>>>;
  readonly generated?: Readonly<Record<string, Immutable<GeneratedSheet>>>;
  readonly previousGenerated?: Readonly<Record<string, Immutable<GeneratedSheet>>>;
  readonly changes: Readonly<Record<string, Iterable<CellChange<AuthoredCell>>>>;
  /** Dispatcher-proven empty authored bases or complete removals. */
  readonly initialLiteralProjectionSheets?: readonly string[];
  readonly documentFormulaFeed?: DocumentFormulaFeed;
  readonly settings: Immutable<WorkbookSettings>;
  readonly registry: FormulaFunctionRegistryReadView;
  readonly createRandomSource?: (sheetId: string, row: number, col: number) => () => number;
  readonly limits: CalculationLimits;
  readonly budget: CalculationBudget;
  readonly full: boolean;
  /** Follow-up derivation may retain unrelated volatile values already evaluated
   * for this command. Dependency-invalidated volatile formulas still rerun. */
  readonly includeVolatile?: boolean;
}) {
  const locations = new LocationCodec(Object.keys(input.sheets));
  const materializer = createProgramMaterializer(), programCodecs: StoredProgramCodec[] = [];
  const compiler = new FormulaProgramCompiler(input.registry);
  const initialProjections = new Set<InitialCalculatedProjection>();
  let activeReadIndex: InitialReadIndexBuilder | ReadIndexEditor | undefined;
  const dependencyEditors = new Map<string, NumericDependencyProjection>();
  function discardOtherInitialProjections(keep: Iterable<CalculatedProjection>) {
    if (!initialProjections.size) return;
    const retained = new Set(keep);
    for (const projection of initialProjections) if (!retained.has(projection)) {
      projection.discard(); initialProjections.delete(projection);
    }
  }
  try {
  function evaluationAt(location: Location) {
    if (!input.replayEvaluations) return input.evaluation;
    const retained = readStoredCell(input.replayEvaluations[location.sheetId] ?? null, location.row, location.col);
    if (!retained.present) throw new TypeError("Missing retained formula evaluation input.");
    return retained.value;
  }
  let depth = 0;
  let fatal: Error | undefined;
  if (!isScopedBudget(input.budget)) throw new TypeError("Formula calculation requires a computation-scoped budget.");
  const scopedBudget = input.budget;
  // A limit exceeded inside one cell formula's own budget scope becomes #CALC! for that cell, in every context (live
  // command, import, load); the load's ledger only reports it. The command's own budget, and limits that span
  // formulas (maxDynamicDepth), are never tolerable: they refuse the command.
  const limitLedger = formulaLimitLedger(input.budget);
  const tolerableFormulaLimit = (error: Error | undefined) =>
    error instanceof CalculationLimitError && error.scope === "formula" && error.limit !== "maxDynamicDepth" ? error : undefined;
  const takeFormulaLimit = (before: Error | undefined): boolean => {
    if (before !== undefined || !tolerableFormulaLimit(fatal)) return false;
    fatal = undefined;
    return true;
  };
  // A command-origin failure always supersedes a pending formula-origin one, so it can never be read as that formula's result.
  const record = (error: CalculationLimitError) => { if (fatal === undefined || (error.scope === "command" && tolerableFormulaLimit(fatal))) fatal = error; };
  function exceed(limit: keyof CalculationLimits, scope: "formula" | "command" = "formula"): never { record(new CalculationLimitError(limit, scope)); throw fatal; }
  function charge(limit: CumulativeCalculationLimit, amount = 1): void {
    try { input.budget.charge(limit, amount); }
    catch (error) {
      if (error instanceof CalculationLimitError) record(error);
      throw error;
    }
  }
  charge("maxMaterializedCells", Object.values(input.tables ?? {}).reduce((count, table) => count + 1 + table.columns.length, 0));
  const tables = detachData<Record<string, SpreadsheetTable>>(input.tables ?? {});
  const programs = { ...input.previousPrograms };
  const selected = createDirtyFormulaSelection({ locations, volatileFormulas: input.includeVolatile === false ? {} : input.previousVolatileFormulas,
    readIndex: input.previousReadIndex, cells: input.previousCells, sheetName: id => input.sheets[id].name });
  const literalProjections = new WeakMap<object, CalculatedCell>();
  function literalProjection(content: Immutable<Extract<AuthoredCell["content"], {kind: "literal"}>>) {
    let projection = literalProjections.get(content);
    if (!projection) {
      projection = ownData({value: content.value});
      literalProjections.set(content, projection);
    }
    return projection;
  }
  // A workbook with no formula programs has no prior formula/spill projection
  // to retire. Derive literal edits during the effect scan, and discard that
  // shortcut if any new formula establishes lifecycle work for this command.
  const documentCoordinates = input.documentFormulaFeed
    ? documentFormulaSources(input.documentFormulaFeed, input.sheets, input.previousCells) : undefined;
  const initialFormulaProjection = Object.values(input.previousPrograms).every(store => store === null);
  const readProgram = initialFormulaProjection ? readUnobservedStoredCell : readStoredCell;
  let literalEditors: Map<string, CalculatedProjection> | undefined = initialFormulaProjection
    ? new Map(Object.keys(input.sheets).map(id => [id, new CellEditor<CalculatedCell>(input.previousCells[id] ?? null, new PackedCellCodec<CalculatedCell>())])) : undefined;
  const initialLiteralSheets = new Set(input.initialLiteralProjectionSheets ?? []);
  let workSinceCheckpoint = 0;
  const releasedClaims = new Set<LocationKey>();
  for (const [sheetId, placed] of Object.entries(input.placed ?? {})) for (const change of placed) {
    const after = change.after.present ? change.after.value.content : undefined;
    const before = change.before.present ? change.before.value.content : undefined;
    if (after?.kind === "formula" && !(before?.kind === "formula" && before.formula === after.formula))
      releasedClaims.add(locations.key({ sheetId, row: change.row, col: change.col }));
  }
  for (const sheetId of Object.keys(documentCoordinates ?? input.changes)) {
    const changes = documentCoordinates ? documentFormulas(input.sheets[sheetId].cells, documentCoordinates[sheetId]) : input.changes[sheetId];
    // A dispatcher-proven complete removal in a workbook with no formulas has
    // no readers, programs or spills to retire. The literal projection below
    // resets this sheet directly, without expanding deleted before records.
    if (literalEditors && initialLiteralSheets.has(sheetId) && input.sheets[sheetId].cells === null) continue;
    const codec = new StoredProgramCodec(); programCodecs.push(codec);
    programs[sheetId] = yield* planCompiledSheet(programs[sheetId] ?? null, codec, changes, compiler,
      () => {if (++workSinceCheckpoint === 128) {workSinceCheckpoint = 0; return true;} return false;},
      (change, content, hadProgram) => {
        // Every authored edit invalidates readers, including input-only changes.
        // Only current or removed formulas need formula lifecycle cleanup.
        if (content?.kind === "formula" || hadProgram) selected.include({sheetId, row: change.row, col: change.col});
        selected.invalidate({sheet: input.sheets[sheetId].name, top: change.row, bottom: change.row, left: change.col, right: change.col}, true);
        if (content?.kind === "formula") literalEditors = undefined;
        if (literalEditors && !initialLiteralSheets.has(sheetId)) {
          const projection = literalEditors.get(sheetId)!;
          // Empty authored records carry formatting/annotations, not literal
          // results. Match the sparse projection rebuilt by native loading.
          if (content?.kind === "literal" && content.value !== null) projection.set(change.row, change.col, literalProjection(content));
          else projection.delete(change.row, change.col);
        }
      });
  }

  // Expanded programs live only in this preparation's bounded cache. Presence
  // scans consult masks and never recreate ASTs or retained lookup records.
  function hasProgram(location: Location): boolean {
    return hasStoredCell(programs[location.sheetId] ?? null, location.row, location.col);
  }

  const nameFormulas = createNameFormulaReader(input.budget, input.registry);
  const conversion = resolveValueConversion(input.settings, readEnvironmentNumeric(input.registry));
  const resolvePivotData = createPivotDataResolver(input.pivots ?? {}, input.pivotResults ?? {}, input.budget, input.settings.locale, readEnvironmentNumeric(input.registry));
  const sheetIdsByName = new Map(Object.entries(input.sheets).map(([id, sheet]) => [sheet.name.toUpperCase(), id]));
  const previousAliases = spillCells(locations, input.previousSpillAnchors);
  let claimAliases = input.claims ? spillCells(locations, input.claims) : previousAliases;
  // Who holds a cell when two spills want it (owner decision Q1; Excel 16.113.3, probed 2026-10-10).
  // A spill HOLDS the cells it shows in the version being replaced: the cells of the anchors in its
  // spill index (calculation.spillAnchors, which is exactly the spill anchors among the saved/calculated
  // cells of that version, so a load derives the same holders from a document as the live run had).
  // A formula that shows #SPILL! or a plain #CYCLE! holds nothing, while a circular spill that keeps
  // its shape holds it. A spill whose anchor is rewritten by a cell write keeps what it holds; one
  // written by any other command (paste, fill, move) is a newcomer and holds nothing, which
  // releasedClaims records. Structural edits carry the held rectangle with its anchor (input.claims).
  // Two spills that overlap are ranked by claimWinner, a function of this holding and of the anchors
  // alone, never of evaluation order.
  // A spill that loses is blocked: it shows #SPILL! (not #CYCLE!) even when its formula is circular, because
  // only a spill that is placed has the shape of a circular one and nothing is placed here.
  const { claimWinner } = createSpillClaims(locations, () => claimAliases, releasedClaims);
  // Tall range reads (A:A) stop below the last row of the range that can hold a value; the
  // rows past it are blank. Only cells inside the range count, so the result depends on
  // nothing but the range. Spill rectangles of every pass are kept (an over-approximation),
  // so a read that missed a spill becomes stale and is redone.
  const spillExtents: { sheetId: string; top: number; bottom: number; left: number; right: number }[] = [];
  // Only spills kept from the previous version: recalculated anchors add theirs when placed,
  // so a load and an edit that end in the same spills read (and charge) the same rows.
  for (const anchors of [input.previousSpillAnchors, input.claims ?? {}]) for (const [sheetId, store] of Object.entries(anchors))
    for (const [row, col, spill] of storedCells(store)) if (locations.hasSheet(sheetId) && !selected.dirty.has(locations.key({ sheetId, row, col })))
      spillExtents.push({ sheetId, top: row, bottom: row + spill.height - 1, left: col, right: col + spill.width - 1 });
  function lastValueRow(sheetId: string, top: number, left: number, bottom: number, right: number): number {
    let last = top - 1;
    const generated = input.generated?.[sheetId];
    const visit = () => charge("maxCellReads");
    for (const store of [input.sheets[sheetId].cells, generated?.cells ?? null] as CellStore<unknown>[])
      for (const [row] of storedCellCoordinatesInRange(store, top, left, bottom, right, visit)) last = Math.max(last, row);
    const overlap = (rect: { top: number; bottom: number; left: number; right: number }) => {
      charge("maxDependencyEdges");
      if (rect.top <= bottom && rect.bottom >= top && rect.left <= right && rect.right >= left) last = Math.max(last, Math.min(rect.bottom, bottom));
    };
    for (const region of generated?.regions ?? []) {
      const bounds = normalizeBounds(region.range);
      overlap({ top: bounds.topLeft.row, bottom: bounds.bottomRight.row, left: bounds.topLeft.col, right: bounds.bottomRight.col });
    }
    for (const spill of spillExtents) if (spill.sheetId === sheetId) overlap(spill);
    return last;
  }
  if (input.pivotDataChanged) {
    for (const [sheetId, store] of Object.entries(input.previousDependencies)) for (const [row, col, dependencies] of storedCells<CalculationDependencies>(store)) {
      charge("maxDependencyEdges");
      if (dependencies.functions.some(fn => fn.id === "getpivotdata")) selected.include({sheetId, row, col});
    }
  }
  if (!equalData(input.tables ?? {}, input.previousTables ?? {})) {
    for (const [sheetId, store] of Object.entries(input.previousDependencies)) for (const [row, col, dependencies] of storedCells<CalculationDependencies>(store)) {
      charge("maxDependencyEdges");
      if (dependencies.tables.length) selected.include({sheetId, row, col});
    }
  }
  if (input.visibilityChanged) {
    for (const [sheetId, store] of Object.entries(input.previousDependencies)) for (const [row, col, dependencies] of storedCells<CalculationDependencies>(store)) {
      charge("maxDependencyEdges");
      if (dependencies.visibility.length) selected.include({sheetId, row, col});
    }
  }
  if (input.full) for (const [sheetId, store] of Object.entries(programs)) for (const [row, col] of storedCellCoordinatesInRange(store, 0, 0, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER)) {
    if (++workSinceCheckpoint === 128) { workSinceCheckpoint = 0; yield; }
    // Every current formula is selected; retain earlier removed owners without
    // traversing their old spill footprints or reverse dependencies again.
    selected.dirty.add(locations.key({ sheetId, row, col }));
  }
  for (const id of new Set([...Object.keys(input.generated ?? {}), ...Object.keys(input.previousGenerated ?? {})])) {
    const next = input.generated?.[id], previous = input.previousGenerated?.[id];
    if (next === previous || !input.sheets[id]) continue;
    for (const region of [...(previous?.regions ?? []), ...(next?.regions ?? [])]) {
      const bounds = normalizeBounds(region.range);
      selected.invalidate({sheet: input.sheets[id].name, top: bounds.topLeft.row, left: bounds.topLeft.col, bottom: bounds.bottomRight.row, right: bounds.bottomRight.col}, false);
    }
  }
  function* cleanProjection() {
    if (literalEditors && selected.dirty.size === 0) {
      for (const id of initialLiteralSheets)
        literalEditors.set(id, new CellEditor(yield* planInitialLiteralProjection(input.sheets[id].cells)));
      return literalEditors;
    }
    const clean = new Map<string, CalculatedProjection>();
    for (const sheetId of Object.keys(input.sheets)) {
      if (initialFormulaProjection) {
        const projection = new InitialCalculatedProjection(input.previousCells[sheetId] ?? null);
        initialProjections.add(projection); clean.set(sheetId, projection);
      } else clean.set(sheetId, new CellEditor<CalculatedCell>(input.previousCells[sheetId] ?? null, new PackedCellCodec<CalculatedCell>()));
    }
    // Clear only the previous formula projection, including removed formulas.
    for (const key of selected.dirty) {
      if (++workSinceCheckpoint === 128) { workSinceCheckpoint = 0; yield; }
      const {sheetId, row, col} = locations.location(key);
      if (!hasStoredCell(input.previousPrograms[sheetId] ?? null, row, col)) continue;
      const editor = clean.get(sheetId);
      if (!editor) continue;
      let spill: {height: number; width: number} | undefined;
      if (editor instanceof CellEditor) {
        const fields = editor.readFields(row, col);
        if (fields?.(["spill", "kind"]) === "anchor")
          spill = {height: fields(["spill", "height"]) as number, width: fields(["spill", "width"]) as number};
      } else {
        const previous = editor.read(row, col);
        if (previous.present && previous.value.spill?.kind === "anchor") spill = previous.value.spill;
      }
      if (spill) {
        for (let r = 0; r < spill.height; r++) for (let c = 0; c < spill.width; c++) {
          if (++workSinceCheckpoint === 128) { workSinceCheckpoint = 0; yield; }
          editor.delete(row + r, col + c);
        }
      } else editor.delete(row, col);
    }
    if (documentCoordinates) for (const [sheetId, coordinates] of Object.entries(documentCoordinates)) {
      const editor = clean.get(sheetId)!;
      for (const [row, col] of storedCellCoordinatesInRange(coordinates, 0, 0, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER)) {
        if (++workSinceCheckpoint === 128) {workSinceCheckpoint = 0; yield;}
        editor.delete(row, col);
      }
    }
    for (const [sheetId, changes] of Object.entries(input.changes)) {
      const editor = clean.get(sheetId)!;
      for (const change of changes) {
        if (++workSinceCheckpoint === 128) { workSinceCheckpoint = 0; yield; }
        if (change.after.present && change.after.value.content.kind === "literal" && change.after.value.content.value !== null) {
          editor.set(change.row, change.col, literalProjection(change.after.value.content));
        } else editor.delete(change.row, change.col);
      }
    }
    return clean;
  }
  // A full recalculation starts as a load does, without the old spills (everything is dirty and they would only order the work).
  let aliases = input.full ? new Map<LocationKey, Location>() : previousAliases;
  // Circular formulas (owner decision Q2): a cycle member keeps its spill geometry, which comes
  // from evaluating it with the members of its own cycle reading as blank (Excel's starting
  // value), and every cell of that range then shows #CYCLE!. Whether a formula is a member can
  // itself depend on the geometry (a spill that covers a cell its own source reads), so cycles are
  // found afresh in every pass and a pass settles only when the cycles it flagged are the ones it
  // found. Three rules make the settled result a function of the authored workbook alone, i.e.
  // equal to what a load recomputes:
  //  1. Members are the strongly connected components of the reads (closeComponent), not just the
  //     formulas on the path that met the cycle, so membership does not depend on evaluation order.
  //     Components found by one pass are flagged from the start of the next.
  //  2. Tie-break: some geometries have no fixed point (membership flips with the geometry it
  //     causes). From pass FREEZE_CYCLES_FROM_PASS on, a formula whose membership changed between
  //     consecutive passes is frozen without a spill for the rest of the command: #SPILL!
  //     when its natural placement is blocked, otherwise #CYCLE!.
  //     Only flipping formulas are frozen, so unrelated cycles in the same command
  //     keep their geometry; if even that does not settle (it should not happen) an edit is rejected
  //     as a calculation limit and a load publishes the last pass, so a user's file still opens.
  //  3. A command that met a circular spill or a blocked spill is calculated a second time from scratch
  //     (ignoring the old spills of the formulas involved and of what they block; the rest keep their
  //     first-run results unless the second run changes cells they read), as a load would, because such results can
  //     have more than one consistent answer and the incremental path may have reached another.
  let restarted = false;
  // Formulas involved in a blocked spill or a circular spill (the blocked formula, whoever blocks it,
  // the members), accumulated over the passes of the first run.
  const contested = new Set<LocationKey>();
  // While the restart runs only these are calculated again; the rest keep their first-run results.
  let restartScope: Set<LocationKey> | undefined;
  let firstRun: { editors: Map<string, CalculatedProjection>; observed: Map<LocationKey, CalculationReads>; projectedAliases: Map<LocationKey, Location> } | undefined;
  const frozenCycles = new Map<LocationKey, { reads: CalculationReads; group: LocationKey; blocked: boolean }>();
  let seededCycles = new Map<LocationKey, LocationKey>();
  let previousMemberExtents = new Map<LocationKey, string>();
  for (let pass = 0; ; pass++) {
    // Retry from the immutable seed, retaining only the first run still needed
    // by restart comparisons. No mutable block is shared between passes.
    discardOtherInitialProjections(firstRun?.editors.values() ?? []);
    // Cycle member -> its cycle (the least member coordinate). Members of one cycle read each other
    // as blank; a member reading another cycle's member sees that cycle's #CYCLE!.
    const cycleKeys = new Map<LocationKey, LocationKey>([...seededCycles, ...[...frozenCycles].map(([key, frozen]): [LocationKey, LocationKey] => [key, frozen.group])]);
    // Tarjan's strongly connected components over the reads of this pass (see closeComponent).
    const components = new Map<LocationKey, { index: number; low: number; stacked: boolean }>();
    const componentStack: LocationKey[] = [];
    const selfReads = new Set<LocationKey>();
    const exactCycles = new Map<LocationKey, LocationKey>();
    let lateMember = false;
    // Off only while a member is evaluated as if its cycle were broken (see calculate).
    let blankMemberReads = true;
    const sameCycle = (a: LocationKey | undefined, b: LocationKey) => blankMemberReads && a !== undefined && cycleKeys.has(a) && cycleKeys.get(a) === cycleKeys.get(b);
    const passDirty = new Set(selected.dirty);
    const passDirtyCount = passDirty.size;
    const editors = yield* cleanProjection();
    const preparedScalars = new Map<string, (row: number, col: number) => ReturnType<typeof calculatedScalarFields> | null>();
    editors.forEach((editor, sheetId) => {
      if (editor instanceof CellEditor) preparedScalars.set(sheetId, editor.prepareFieldSelector(calculatedScalarFields));
    });
    const states = new Map<LocationKey, "evaluating" | "done">();
    const activePath: LocationKey[] = [];
    const observed = new Map<LocationKey, CalculationReads>();
    const collector = () => observed.get(activePath[activePath.length - 1]);
    const trackedRegistry: FormulaFunctionRegistryReadView = Object.freeze(Object.assign(Object.create(null), input.registry, {
      getFunctionDefinition: Object.freeze((id: string | null | undefined) => {
        const definition = input.registry.getFunctionDefinition(id);
        if (definition) collector()?.function(definition.id, definition.volatile ?? false);
        return definition;
      }),
      resolveFunctionDefinition: Object.freeze((name: string) => {
        const definition = input.registry.resolveFunctionDefinition(name);
        if (definition) collector()?.function(definition.id, definition.volatile ?? false);
        return definition;
      }),
    }));
    const activeNames = new Set<string>();
    const expressionDepth = new WeakMap<object, number>();
    // A spill that lands on a cell some formula already read this pass makes that read stale,
    // so the pass cannot settle. Reads are not recorded per cell: single-cell reads go in a key
    // set, finished range reads are kept as rectangles, and a range read in progress keeps its
    // cursor. Each new spill is checked against them when it is placed, so a workbook
    // without spills pays one rectangle per range read.
    let staleRead = false;
    // Each read remembers who made it: a cycle member reading a cell that another member's spill
    // later covers saw blank, which is exactly what members read of each other, so it is not stale.
    const singleReads = new Map<LocationKey, LocationKey | undefined>();
    const moreReaders = new Map<LocationKey, Set<LocationKey | undefined>>(); // only for cells read by several formulas
    type ReadRect = { sheetId: string; top: number; left: number; bottom: number; right: number; reader: LocationKey | undefined };
    const finishedRangeReads: ReadRect[] = [];
    const activeRangeReads: (ReadRect & { cursor: number })[] = [];
    const projectedAliases = new Map([...previousAliases].filter(([, anchor]) => !selected.dirty.has(locations.key(anchor))));
    const blockedSpills = new Set<LocationKey>();
    const requiredGrid: Record<string, { rows: number; cols: number }> = {};

    function write(location: Location, cell: CalculatedCell): void {
      const original = readStoredCell(input.previousCells[location.sheetId] ?? null, location.row, location.col);
      editors.get(location.sheetId)!.set(location.row, location.col,
        original.present && equalData(original.value, cell) ? original.value : cell);
    }

    function currentValue(location: Location): CellValue {
      const generated = input.generated?.[location.sheetId];
      if (generated) {
        const cell = readStoredCell<GeneratedCell>(generated.cells, location.row, location.col);
        if (cell.present) return restoreValue(cell.value.value);
        if (generated.regions.some(region => isCoordInBounds(normalizeBounds(region.range), location))) return null;
      }
      const editor = editors.get(location.sheetId)!;
      if (editor instanceof InitialCalculatedProjection) return editor.readScalar(location.row, location.col);
      if (editor instanceof CellEditor) {
        const scalar = preparedScalars.get(location.sheetId)!(location.row, location.col);
        if (scalar === null) return null;
        if (scalar) return scalarDomainValue(scalar);
      }
      const value = editor.read(location.row, location.col);
      return value.present ? restoreValue(value.value.value) : null;
    }

    function read(sheet: string, row: number, col: number, record = true): CellValue {
      if (record) collector()?.rangeFields("values", sheet, row, col, row, col);
      charge("maxCellReads");
      const sheetId = sheetIdsByName.get(sheet.toUpperCase());
      if (!sheetId || !isCellCoordinate(row, col)) return new SpreadsheetError(ErrorType.REF);
      const location = { sheetId, row, col };
      // A cycle member starts from blank when it reads another member (Excel's
      // starting value); the members' results are then replaced by #CYCLE!.
      const reader = activePath[activePath.length - 1];
      if (hasProgram(location)) {
        const value = calculate(location), key = locations.key(location);
        noteRead(reader, key);
        return sameCycle(reader, key) ? null : value;
      }
      // The first pass has no spill map of its own: the previous version's range
      // of a re-evaluated anchor is stale, so an anchor's old result must not
      // feed (or cycle through) its own new evaluation.
      const key = locations.key(location);
      const anchor = projectedAliases.get(key) ?? (pass > 0 ? aliases.get(key) : undefined);
      if (anchor) {
        // A cell inside a spill depends on the cell that owns it: editing the anchor
        // must revisit readers even when the new spill no longer covers this cell.
        collector()?.rangeFields("values", input.sheets[anchor.sheetId].name, anchor.row, anchor.col, anchor.row, anchor.col);
        calculate(anchor);
        noteRead(reader, locations.key(anchor));
        if (cycleKeys.has(locations.key(anchor))) return sameCycle(reader, locations.key(anchor)) ? null : new SpreadsheetError(ErrorType.CYCLE);
      }
      if (record) {
        const key = locations.key(location);
        if (!singleReads.has(key)) singleReads.set(key, reader);
        else if (singleReads.get(key) !== reader) {
          const others = moreReaders.get(key);
          if (others) others.add(reader); else moreReaders.set(key, new Set([reader]));
        }
      }
      return currentValue(location);
    }

    function project(location: Location, outcome: FormulaResult | FormulaEvaluationResult): void {
      const evaluated = formulaResult(outcome);
      const zero = readEnvironmentNumeric(input.registry).fromNumber(0);
      // Only published cell results lose blankness; evaluation inputs remain unchanged.
      const result = evaluated.value === null ? zero : evaluated.value;
      const presentation=(row:number,col:number)=>{
        const target=evaluated.hyperlinkTargets?.[row]?.[col];
        const value=isArrayLikeValue(result)?result.values[row]?.[col]:result;
        return target!=null&&!isError(value)?{hyperlinkTarget:target}:{};
      };
      if (!isArrayLikeValue(result)) {
        const fields = storeFormulaScalarFields(result);
        const link=presentation(0,0);
        if(link.hyperlinkTarget!==undefined&&fields[0]!=="error"){
          write(location,{value:documentValueFromFields(fields),...link});return;
        }
        const editor = editors.get(location.sheetId)!;
        if (editor instanceof InitialCalculatedProjection) editor.setScalar(location.row, location.col, fields);
        else {
          const read = readStoredCellFields(input.previousCells[location.sheetId] ?? null, location.row, location.col);
          const previous = read && calculatedScalarFields(read);
          if (editor instanceof CellEditor && previous && equalScalarFields(previous, fields)) editor.revert(location.row, location.col);
          else editor.set(location.row, location.col, {value: documentValueFromFields(fields)});
        }
        return;
      }
      // Geometry first: a uniform-tail array's dense rows are built only after the limits pass.
      const array = {height: result.height, width: result.width};
      if (!Number.isSafeInteger(array.height) || array.height < 1 || !Number.isSafeInteger(array.width) || array.width < 1
        || !Number.isSafeInteger(location.row + array.height) || !Number.isSafeInteger(location.col + array.width)) {
        write(location, {value: storeValue(new SpreadsheetError(ErrorType.VALUE))}); return;
      }
      if (!spillWithinArrayLimit(array.height, array.width, input.limits.maxArrayCells)) exceed("maxArrayCells");
      charge("maxMaterializedCells", array.height * array.width);
      const sheet = input.sheets[location.sheetId];
      let values;
      try {
        const rows = result.values;
        values = Array.from({ length: array.height }, (_, row) => {
          const source = rows[row];
          if (source !== undefined && !Array.isArray(source)) throw new TypeError("Invalid formula array row.");
          return Array.from({ length: array.width }, (_, col) => storeValue(
            source?.[col] ?? zero,
          ));
        });
      } catch (error) {
        if (!(error instanceof TypeError)) throw error;
        write(location, {value: storeValue(new SpreadsheetError(ErrorType.VALUE))}); return;
      }
      if (array.height === 1 && array.width === 1) { write(location, { value: values[0][0],...presentation(0,0) }); return; }
      const occupancy = { sheet: sheet.name, top: location.row, left: location.col,
        bottom: location.row + array.height - 1, right: location.col + array.width - 1 };
      collector()?.range("occupancy", occupancy);
      selected.invalidate(occupancy, false);
      // Table geometry is an occupancy dependency even without a structured
      // reference: a later table edit can block or release this spill.
      collector()?.table(undefined, location.sheetId);
      charge("maxDependencyEdges");
      const spillBounds = {topLeft: {row: location.row, col: location.col},
        bottomRight: {row: occupancy.bottom, col: occupancy.right}};
      let blocked = occupancy.bottom >= MAX_ROWS || occupancy.right >= MAX_COLS;
      for (const id in sheet.merges) {
        if (!Object.hasOwn(sheet.merges, id)) continue;
        charge("maxDependencyEdges");
        if (doBoundsIntersect(normalizeBounds(sheet.merges[id]), spillBounds)) { blocked = true; break; }
      }
      if (!blocked) for (const region of input.generated?.[location.sheetId]?.regions ?? []) {
        charge("maxDependencyEdges");
        if (doBoundsIntersect(normalizeBounds(region.range), spillBounds)) { blocked = true; break; }
      }
      if (!blocked) for (const id in tables) {
        if (!Object.hasOwn(tables, id)) continue;
        charge("maxDependencyEdges");
        const table = tables[id];
        if (table.sheetId === location.sheetId && doBoundsIntersect(normalizeBounds(table.range), spillBounds)) { blocked = true; break; }
      }
      if (!blocked) blocked = spillHasAuthoredObstruction(location, array.height, array.width, sheet.cells, () => charge("maxCellReads"));
      // Other spills on the cells: the ones already placed in this pass, and (a hint, verified at the end
      // of the pass) the ones the previous pass placed that this pass has not reached yet.
      const self = locations.key(location);
      const { placedRivals, hintedRivals, contested: collided } = blocked
        ? { placedRivals: new Map<LocationKey, LocationKey[]>(), hintedRivals: new Map<LocationKey, LocationKey[]>(), contested: [] }
        : scanSpillRivals(locations, location, array.height, array.width, projectedAliases, aliases);
      for (const key of collided) contested.add(key);
      // A rival that outranks this spill blocks it. A hinted rival (placed by the previous pass) that this pass
      // does not place after all changes the placements, so the pass does not settle and the block is lifted.
      if ([...placedRivals, ...hintedRivals].some(([rival, cells]) => claimWinner(self, rival, cells) !== self)) blocked = true;
      if (blocked) {
        blockedSpills.add(self);
        contested.add(self);
        for (const rival of [...placedRivals.keys(), ...hintedRivals.keys()]) contested.add(rival);
        for (let row = 0; row < array.height; row++) for (let col = 0; col < array.width; col++) {
          const target = { ...location, row: location.row + row, col: location.col + col };
          if ((row || col) && hasProgram(target)) contested.add(locations.key(target));
        }
        write(location, { value: storeValue(new SpreadsheetError(ErrorType.SPILL)) }); return;
      }
      for (const rival of placedRivals.keys()) evict(rival);
      if (!staleRead) staleRead = spillLandsOnRead(location, array.height, array.width);
      const anchor = locations.location(self);
      for (let row = 0; row < array.height; row++) for (let col = 0; col < array.width; col++) {
        const target = { ...location, row: location.row + row, col: location.col + col };
        write(target, { value: values[row][col],...presentation(row,col), spill: !row && !col
          ? { kind: "anchor", height: array.height, width: array.width }
          : { kind: "child", anchor: { row: location.row, col: location.col } } });
        if (row || col) projectedAliases.set(locations.key(target), anchor);
      }
      const previous = requiredGrid[location.sheetId] ?? { rows: 0, cols: 0 };
      requiredGrid[location.sheetId] = {
        rows: Math.max(previous.rows, location.row + array.height), cols: Math.max(previous.cols, location.col + array.width),
      };
      spillExtents.push({ sheetId: location.sheetId, top: location.row, bottom: location.row + array.height - 1, left: location.col, right: location.col + array.width - 1 });
    }

    // A spill that outranks one already placed takes its cells: the placed one shows #SPILL! and the
    // pass is repeated (its readers saw the old cells). Only a spill calculated in this pass can lose: a
    // spill kept from the previous version holds every cell it covers, so no rival outranks it. A pass limit
    // bounds a command whose rankings do not settle.
    function evict(key: LocationKey): void {
      const at = locations.location(key), extent = collapseSpillMembers(locations, editors.get(at.sheetId)!, projectedAliases, at);
      if (!extent) return;
      const { height, width } = extent;
      blockedSpills.add(key);
      write(at, { value: storeValue(new SpreadsheetError(ErrorType.SPILL)) });
      selected.invalidate({ sheet: input.sheets[at.sheetId].name, top: at.row, left: at.col, bottom: at.row + height - 1, right: at.col + width - 1 }, false);
      staleRead = true;
    }

    // Did any read of the spill's non-anchor cells already happen in this pass?
    function spillLandsOnRead(anchor: Location, height: number, width: number): boolean {
      const bottom = anchor.row + height - 1, right = anchor.col + width - 1;
      // Reads by cycle members of a cycle member's spill are exempt (see singleReads).
      const anchorKey = locations.key(anchor);
      const stale = (reader: LocationKey | undefined) => !sameCycle(reader, anchorKey);
      if (singleReads.size) for (let r = 0; r < height; r++) for (let c = 0; c < width; c++) {
        if (!r && !c) continue;
        const cell = locations.key({ sheetId: anchor.sheetId, row: anchor.row + r, col: anchor.col + c });
        if (singleReads.has(cell) && (stale(singleReads.get(cell)) || [...moreReaders.get(cell) ?? []].some(stale))) return true;
      }
      const overlap = (rect: ReadRect) => {
        if (rect.sheetId !== anchor.sheetId) return undefined;
        const top = Math.max(rect.top, anchor.row), left = Math.max(rect.left, anchor.col);
        const lastRow = Math.min(rect.bottom, bottom), lastCol = Math.min(rect.right, right);
        if (top > lastRow || left > lastCol) return undefined;
        return { top, left, cells: (lastRow - top + 1) * (lastCol - left + 1) };
      };
      for (const rect of finishedRangeReads) {
        const hit = overlap(rect);
        // The anchor itself is a formula cell, read through calculate(), never stale.
        if (hit && !(hit.cells === 1 && hit.top === anchor.row && hit.left === anchor.col) && stale(rect.reader)) return true;
      }
      for (const rect of activeRangeReads) {
        const hit = overlap(rect);
        if (!hit || (hit.cells === 1 && hit.top === anchor.row && hit.left === anchor.col) || !stale(rect.reader)) continue;
        // Only cells before the cursor (row-major) were read already.
        if ((hit.top - rect.top) * (rect.right - rect.left + 1) + hit.left - rect.left < rect.cursor) return true;
      }
      return false;
    }

    // A circular formula keeps its spill geometry (as in Excel) but every cell of it
    // is #CYCLE! (owner decision Q2 replaces Excel's order-dependent 0/stale values).
    function cycleShaped(value: FormulaResult): FormulaResult {
      const cycle = () => new SpreadsheetError(ErrorType.CYCLE);
      if (!isArrayLikeValue(value)) return cycle();
      const {height, width} = value;
      if (!Number.isSafeInteger(height) || !Number.isSafeInteger(width) || height < 1 || width < 1) return cycle();
      return { kind: "array", height, width,
        values: Array.from({ length: height }, () => Array.from({ length: width }, cycle)) } as FormulaResult;
    }

    // A read that could never be read cell by cell within the limits (A:A) stops below the last
    // row that can hold a value. Smaller reads keep their exact cost, whatever the formula spent.
    function tallRead(height: number, width: number): boolean {
      return height > input.limits.maxArrayCells / width || height > input.limits.maxCellReads / width;
    }

    /** Reads to the extent are cell by cell; the rows past it are blank. The whole rectangle is
     * recorded as read, so a spill placed past the extent later makes the read stale. */
    function getRangeExtent(sheet: string, startRow: number, startCol: number, endRow: number, endCol: number): number {
      collector()?.rangeFields("values", sheet, startRow, startCol, endRow, endCol);
      if (![startRow, startCol, endRow, endCol].every(n => Number.isSafeInteger(n) && n >= 0) || endRow < startRow || endCol < startCol) exceed("maxArrayCells");
      const sheetId = sheetIdsByName.get(sheet.toUpperCase());
      if (sheetId === undefined || !tallRead(endRow - startRow + 1, endCol - startCol + 1)) return endRow;
      const bottom = lastValueRow(sheetId, startRow, startCol, endRow, endCol);
      if (bottom < endRow) finishedRangeReads.push({ sheetId, top: bottom + 1, left: startCol, bottom: endRow, right: endCol, reader: activePath[activePath.length - 1] });
      return bottom;
    }

    function getRangeValues(sheet: string, startRow: number, startCol: number, endRow: number, endCol: number): CellValue[][] {
      collector()?.rangeFields("values", sheet, startRow, startCol, endRow, endCol);
      const height = endRow - startRow + 1, width = endCol - startCol + 1;
      if (![startRow, startCol, endRow, endCol].every(n => Number.isSafeInteger(n) && n >= 0) || height < 1 || width < 1) exceed("maxArrayCells");
      const sheetId = sheetIdsByName.get(sheet.toUpperCase()), tall = tallRead(height, width);
      if (tall && sheetId === undefined) {
        // A missing worksheet is #REF! in every cell, never blank.
        charge("maxMaterializedCells", height * width);
        const missing = Object.freeze(Array.from({ length: width }, () => new SpreadsheetError(ErrorType.REF))) as CellValue[];
        return Array.from({ length: height }, () => missing);
      }
      if (!tall) charge("maxMaterializedCells", height * width);
      const extent = () => tall ? lastValueRow(sheetId!, startRow, startCol, endRow, endCol) : endRow;
      let lastRow = extent();
      const values: CellValue[][] = [];
      // One rectangle for the whole read: cells past the cursor are still to be read, so a spill
      // that lands there while the extent is read is picked up by the extent check below.
      const active = sheetId === undefined ? undefined : { sheetId, top: startRow, left: startCol, bottom: endRow, right: endCol, cursor: 0, reader: activePath[activePath.length - 1] };
      if (active) activeRangeReads.push(active);
      try {
        for (let row = startRow; row <= lastRow; row++) {
          if (row === startRow || values.length % 64 === 0) {
            const rows = lastRow - row + 1;
            if (values.length + rows > input.limits.maxArrayCells / width) exceed("maxArrayCells");
            if (rows > input.budget.remaining("maxCellReads") / width) exceed("maxCellReads");
          }
          const line: CellValue[] = [];
          for (let col = startCol; col <= endCol; col++) {
            if (active) active.cursor = (row - startRow) * width + col - startCol;
            line.push(read(sheet, row, col, false));
          }
          values.push(line);
          if (row === lastRow && tall) lastRow = Math.max(lastRow, extent());
        }
      } finally { if (active) activeRangeReads.pop(); }
      if (active) { active.cursor = values.length * width; finishedRangeReads.push(active); }
      if (tall) charge("maxMaterializedCells", values.length * width);
      const tail = height - values.length;
      if (tail) {
        // Consumers may visit every tail cell, so the tail is bounded by the same budget.
        charge("maxMaterializedCells", tail * width);
        const blank = Object.freeze(Array.from({ length: width }, () => null)) as CellValue[];
        const read_ = values.length;
        for (let row = 0; row < tail; row++) values.push(blank);
        markBlankTail(values, read_);
      }
      return values;
    }

    function referenceFromBounds(bounds: FormulaReferenceBounds, deferred = false) {
      const read = (target: FormulaReferenceBounds) => getRangeValues(target.sheet, target.startRow, target.startCol,
        target.startRow + target.height - 1, target.startCol + target.width - 1);
      return deferred ? createDeferredReferenceValue(bounds, read) : createReferenceValue({...bounds, values: read(bounds)});
    }

    function nameExpression(defined: Immutable<NamedRange>, caller: EvalContext) {
      if (defined.refersTo === undefined) return undefined;
      const baseCell = defined.baseCell ?? defined.start;
      const currentCell = caller.currentCell ?? baseCell;
      const callerSheetId = sheetIdsByName.get(caller.currentSheet.toUpperCase());
      if (!callerSheetId) return undefined;
      let translated: string | undefined;
      try { translated = nameFormulas.resolve(defined, {sheetId: callerSheetId, cell: currentCell}); }
      catch (error) {
        if (error instanceof CalculationLimitError) record(error); else if (error instanceof Error) fatal ??= error;
        throw error;
      }
      if (translated === undefined) return undefined;
      const expression = getFormulaExpression(translated);
      if (expression === null) return undefined;
      const scope = getNamedRangeScope(defined);
      const sheetId = scope.kind === "worksheet" ? scope.sheetId : sheetIdsByName.get(caller.currentSheet.toUpperCase());
      if (!sheetId || !Object.hasOwn(input.sheets, sheetId)) return undefined;
      try { return { node: parse(tokenize(expression, {decimalSeparator: "."}), { functionRegistry: input.registry }), location: { sheetId, ...currentCell } }; }
      catch { return undefined; }
    }

    // Named expressions can change their reference sheet without becoming a
    // separately authored formula cell. Replay inputs stay with the origin.
    function makeContext(location: Location, evaluationLocation: Location = location): EvalContext {
      return {
          conversion, numeric: conversion.numeric, currentSheet: input.sheets[location.sheetId].name,
          currentCell: { row: location.row, col: location.col }, clock: evaluationAt(evaluationLocation)!, functionRegistry: trackedRegistry,
          random: input.replayEvaluations
            ? createEvaluationRandom(evaluationAt(evaluationLocation)!.randomSeed, ["cell", location.sheetId, location.row, location.col])
            : input.createRandomSource?.(location.sheetId, location.row, location.col),
          resources: {
            step: () => charge("maxExpressionSteps"),
            reserveArray(height, width) {
              if (!Number.isSafeInteger(height) || !Number.isSafeInteger(width) || height < 1 || width < 1
                || height > input.limits.maxArrayCells / width) exceed("maxArrayCells");
              charge("maxMaterializedCells", height * width);
            },
            reserveTail: (rows, width) => charge("maxMaterializedCells", rows * width),
          },
          getCellValue: read,
          resolveSpillReference(sheet, row, col, referenceIntent = false) {
            // Read even absent/invalid anchors: the dependency is needed when a
            // formula appears, changes shape, or recovers from an obstruction.
            read(sheet, row, col);
            const sheetId = sheetIdsByName.get(sheet.toUpperCase());
            if (!sheetId || !hasProgram({sheetId, row, col})) return new SpreadsheetError(ErrorType.REF);
            const cell = editors.get(sheetId)!.read(row, col);
            const spill = cell.present && cell.value.spill?.kind === "anchor" ? cell.value.spill : {height: 1, width: 1};
            return referenceFromBounds({sheet: input.sheets[sheetId].name, startRow: row, startCol: col,
              height: spill.height, width: spill.width}, referenceIntent);
          },
          resolvePivotData: request => {
            const {sheet, row, col} = request.pivotTable;
            collector()?.function("getpivotdata", input.registry.getFunctionDefinition("getpivotdata")?.volatile ?? false);
            collector()?.rangeFields("values", sheet, row, col, row, col);
            charge("maxDependencyEdges");
            const sheetId = sheetIdsByName.get(sheet.toUpperCase());
            try { return sheetId ? resolvePivotData(sheetId, row, col, {dataField: request.dataField, items: request.items}) : new SpreadsheetError(ErrorType.REF); }
            catch (error) { if (error instanceof CalculationLimitError) record(error); else if (error instanceof Error) fatal ??= error; throw error; }
          },
          getCellInput: (sheet, row, col) => {
            collector()?.rangeFields("inputs", sheet, row, col, row, col);
            charge("maxCellReads");
            const sheetId = sheetIdsByName.get(sheet.toUpperCase());
            if (!sheetId || !isCellCoordinate(row, col)) return null;
            const cell = readStoredCell<AuthoredCell>(input.sheets[sheetId].cells, row, col);
            return cell.present ? cell.value.content.kind === "formula" ? cell.value.content.formula : cell.value.content.input : null;
          },
        getRangeValues, getRangeExtent,
          isRowFiltered(sheet, row) {
            charge("maxCellReads"); charge("maxDependencyEdges");
            collector()?.visibility(sheet, row, "filtered");
            const id = sheetIdsByName.get(sheet.toUpperCase());
            return id !== undefined && input.filteredRows?.[id]?.[row] === true;
          },
          isSheetFilterMode(sheet) {
            charge("maxCellReads"); charge("maxDependencyEdges");
            // Any visibility record change invalidates all visibility readers.
            collector()?.visibility(sheet, 0, "filtered");
            const id = sheetIdsByName.get(sheet.toUpperCase());
            return id !== undefined && input.filterMode?.[id] === true;
          },
          isRowManuallyHidden(sheet, row) {
            charge("maxCellReads"); charge("maxDependencyEdges");
            collector()?.visibility(sheet, row, "hidden");
            const id = sheetIdsByName.get(sheet.toUpperCase());
            if (id === undefined) return false;
            const targetSheet = input.sheets[id];
            charge("maxDependencyEdges", targetSheet.rowGroups?.length ?? 0);
            return targetSheet.hiddenRows?.[row] === true || isWorksheetOutlineIndexHidden(targetSheet.rowGroups, row);
          },
          resolveStructuredReference(this: EvalContext, reference, referenceIntent = false) {
            const sheetId = sheetIdsByName.get(this.currentSheet.toUpperCase())!;
            collector()?.table(reference.tableName, sheetId);
            charge("maxDependencyEdges");
            const resolved = resolveStructuredReferenceBounds(reference, {tables, currentSheetId: sheetId, currentCell: this.currentCell});
            if (resolved instanceof SpreadsheetError) return resolved;
            const sheet = input.sheets[resolved.sheetId]?.name;
            if (!sheet) return new SpreadsheetError(ErrorType.REF);
            const {topLeft, bottomRight} = resolved.bounds;
            return referenceFromBounds({sheet, startRow: topLeft.row, startCol: topLeft.col,
              height: bottomRight.row - topLeft.row + 1, width: bottomRight.col - topLeft.col + 1}, referenceIntent);
          },
          resolveDefinedName(this: EvalContext, name: string, qualifier?: string, referenceResult = false) {
            const callerSheetId = sheetIdsByName.get(this.currentSheet.toUpperCase())!;
            collector()?.name(name, qualifier, callerSheetId);
            const defined = resolveStoredName(input.names, name, callerSheetId, qualifier,
              name => sheetIdsByName.get(name.toUpperCase()), input.settings.workbookName);
            if (!defined) return undefined;
            if (defined.referenceError || !Object.hasOwn(input.sheets, defined.sheetId)) return new SpreadsheetError(ErrorType.REF);
            if (defined.refersTo !== undefined) {
              const key = getNamedRangeStorageKey(defined.name, getNamedRangeScope(defined));
              if (activeNames.has(key)) return new SpreadsheetError(ErrorType.CYCLE);
              const expression = nameExpression(defined, this);
              if (!expression) return new SpreadsheetError(ErrorType.NAME);
              if (++depth > input.limits.maxDynamicDepth) exceed("maxDynamicDepth", "command");
              charge("maxFormulaEvaluations");
              activeNames.add(key);
              try {
                const context = makeContext(expression.location, evaluationLocation);
                const cancelAtRoot = cancelsAtFormulaRoot(expression.node);
                const result = cancelAtRoot ? evaluateFormulaRootResult(expression.node, context, true).value
                  : referenceResult ? evaluateReferenceResult(expression.node, context).value : evaluate(expression.node, context);
                // undefined means "name not found" to the domain evaluator;
                // a resolved definition returning it is instead an invalid value.
                return result === undefined ? new SpreadsheetError(ErrorType.VALUE) : result;
              }
              finally { activeNames.delete(key); depth--; }
            }
            const sheet = input.sheets[defined.sheetId].name;
            return referenceFromBounds({sheet, startRow: defined.start.row, startCol: defined.start.col,
              height: defined.end.row - defined.start.row + 1, width: defined.end.col - defined.start.col + 1}, referenceResult);
          },
          resolveDefinedNameExpression: function resolveDefinedNameExpression(this: EvalContext, name: string, qualifier?: string) {
            const callerSheetId = sheetIdsByName.get(this.currentSheet.toUpperCase())!;
            collector()?.name(name, qualifier, callerSheetId);
            const defined = resolveStoredName(input.names, name, callerSheetId, qualifier,
              name => sheetIdsByName.get(name.toUpperCase()), input.settings.workbookName);
            if (!defined?.refersTo || defined.referenceError) return undefined;
            let parent = Object.getPrototypeOf(this);
            while (parent && !expressionDepth.has(parent)) parent = Object.getPrototypeOf(parent);
            const currentDepth = (parent ? expressionDepth.get(parent)! : 0) + 1;
            if (currentDepth > input.limits.maxDynamicDepth) exceed("maxDynamicDepth", "command");
            expressionDepth.set(this, currentDepth);
            charge("maxFormulaEvaluations");
            const expression = nameExpression(defined, this);
            const context = Object.create(this) as EvalContext;
            context.names = undefined;
            context.resultNames = undefined;
            context.resolveDefinedNameExpression = resolveDefinedNameExpression;
            return expression ? { node: expression.node, currentSheet: input.sheets[expression.location.sheetId].name,
              currentCell: { row: expression.location.row, col: expression.location.col }, context } : undefined;
          },
        };
    }

    // Make `participants` one cycle, merging any cycle they already belong to.
    function flagCycle(participants: readonly LocationKey[]): void {
      const merged = new Set(participants.map(participant => cycleKeys.get(participant) ?? participant));
      const group = [...merged].reduce((least, id) => locations.compare(id, least) < 0 ? id : least);
      for (const [member, id] of cycleKeys) if (merged.has(id)) cycleKeys.set(member, group);
      for (const participant of participants) cycleKeys.set(participant, group);
    }

    // `reader` read formula `target`: while the target's component is still open the reader belongs to it.
    function noteRead(reader: LocationKey | undefined, target: LocationKey): void {
      if (reader === undefined) return;
      const read = components.get(target);
      if (!read?.stacked) return;
      const node = components.get(reader)!;
      if (read.low < node.low) node.low = read.low;
      if (reader === target) selfReads.add(reader);
    }

    // A finished formula that is the root of a component closes it. Depth-first detection alone
    // only flags the formulas on the path that met the cycle, so a member reached later by another
    // route would escape (and which ones escape would depend on evaluation order); the component
    // is every member, whatever the order.
    function closeComponent(key: LocationKey): void {
      if (components.get(key)!.low !== components.get(key)!.index) return;
      const members: LocationKey[] = [];
      let member: LocationKey;
      do { member = componentStack.pop()!; components.get(member)!.stacked = false; members.push(member); } while (member !== key);
      if (members.length === 1 && !selfReads.has(key)) return;
      if (members.some(participant => !cycleKeys.has(participant))) lateMember = true;
      flagCycle(members);
      for (const participant of members) exactCycles.set(participant, cycleKeys.get(participant)!);
    }

    // A member's blank-read result says nothing about where it would spill if its cycle did not
    // exist, yet that is where it lands the moment a neighbouring change breaks the cycle (a
    // later write on those cells blocks or frees it). Reading the members' results as an outsider
    // does makes the member depend on the occupancy of that range too, so it is revisited then.
    // It runs after every formula of the pass is calculated, so that nothing evaluated for the first
    // time can see members as non-blank.
    const brokenCycleShapes: { location: Location; key: LocationKey; evaluateAgain: () => FormulaResult }[] = [];
    function noteBrokenCycleShapes(): void {
      blankMemberReads = false;
      try {
        for (const { location, key, evaluateAgain } of brokenCycleShapes) {
          let tolerated = false;
          try { isolateFormula(scopedBudget, () => {
          const before = fatal;
          activePath.push(key);
          let natural: FormulaResult;
          try { natural = evaluateAgain(); } finally { activePath.pop(); }
          if (fatal) {
            if (!takeFormulaLimit(before)) throw fatal;
            // The probe is part of this cell's own evaluation: it is a resource error, shown without a shape.
            tolerated = true;
            collapseToResourceError(location);
            return;
          }
          if (!isArrayLikeValue(natural)) return;
          const { height, width } = natural;
          if (!Number.isSafeInteger(height) || !Number.isSafeInteger(width) || height < 1 || width < 1 || height * width === 1) return;
          observed.get(key)!.range("occupancy", { sheet: input.sheets[location.sheetId].name, top: location.row, left: location.col,
            bottom: location.row + height - 1, right: location.col + width - 1 });
          // A blocked spill occupies no cells and cannot be circular through its would-be children.
          // Test its natural geometry before the cycle tie-break: Excel 16.113.3, 2026-10-12,
          // probe-blocked-cycle.json (blocked-self) shows #SPILL! even after full rebuild.
          if (spillHasAuthoredObstruction(location, height, width, input.sheets[location.sheetId].cells, () => charge("maxCellReads"))) blockedSpills.add(key);
          }); } catch (error) { if (!(tolerated && error instanceof CalculationLimitError)) throw error; }
        }
      } finally { blankMemberReads = true; }
    }

    // A cell whose tolerated limit was hit after it was projected: #CALC! without any spill, recorded in the ledger.
    // The anchors no longer match the previous pass, so the pass repeats and its readers recalculate.
    function collapseToResourceError(location: Location): void {
      const extent = collapseSpillMembers(locations, editors.get(location.sheetId)!, projectedAliases, location);
      if (extent) selected.invalidate({ sheet: input.sheets[location.sheetId].name, top: location.row, left: location.col,
        bottom: location.row + extent.height - 1, right: location.col + extent.width - 1 }, false);
      write(location, { value: storeValue(new SpreadsheetError(ErrorType.CALC)) });
      limitLedger?.settle(location.sheetId, location.row, location.col, true);
    }

    function calculate(location: Location): CellValue {
      const key = locations.key(location);
      if (!passDirty.has(key)) return currentValue(location);
      if (states.get(key) === "done") return currentValue(location);
      if (states.get(key) === "evaluating") {
        flagCycle(activePath.slice(activePath.indexOf(key)));
        return currentValue(location);
      }
      const frozen = frozenCycles.get(key);
      if (frozen) {
        observed.set(key, frozen.reads);
        limitLedger?.settle(location.sheetId, location.row, location.col, false);
        write(location, { value: storeValue(new SpreadsheetError(frozen.blocked ? ErrorType.SPILL : ErrorType.CYCLE)) });
        states.set(key, "done");
        return currentValue(location);
      }
      if (!hasProgram(location)) return currentValue(location);
      // Document loading meters each formula as its own computation; edits keep
      // one cumulative budget for the command. Dependencies opened while reading
      // get their own scope, so this one covers only this formula's work.
      let tolerated = false;
      try {
      return isolateFormula(scopedBudget, () => {
        // A tolerated limit belongs to the one formula that hit it. A formula evaluated while an outer
        // formula's tolerated limit is pending (a dynamic reference) starts clean and the outer limit is restored after.
        const inherited = tolerableFormulaLimit(fatal);
        if (inherited) fatal = undefined;
        try {
        const before = fatal;
        if (++depth > input.limits.maxDynamicDepth) exceed("maxDynamicDepth", "command");
        charge("maxFormulaEvaluations");
        states.set(key, "evaluating");
        observed.set(key, new CalculationReads());
        const order = components.size;
        components.set(key, { index: order, low: order, stacked: true });
        componentStack.push(key);
        activePath.push(key);
        const run = () => {
          const context = makeContext(location);
          if (documentCoordinates) {
            const scalar = evaluateStoredScalarAt(programs[location.sheetId] ?? null, location.row, location.col, context, input.registry);
            if (scalar !== undefined) return scalar;
          }
          const program = readProgram(programs[location.sheetId] ?? null, location.row, location.col);
          if (!program.present) throw Error("Prepared formula program is missing.");
          const scalar = documentCoordinates ? undefined : evaluateStoredScalarProgram(program.value, context, input.registry);
          if (scalar !== undefined) return scalar;
          const logical = materializer.read(program.value);
          const result = logical.kind === "invalid"
          ? new SpreadsheetError(ErrorType.NAME, logical.message)
          // Eligibility excludes all paths that expose AST nodes to extensions.
          : evaluateFormulaRootResult(logical.canEvaluateOwnedAst ? logical.ast as ASTNode
            : detachData<ASTNode>(logical.ast), context, logical.cancelsAtRoot);
          // Final references become published values here, while this formula is
          // still on the active path. Reading later in project() would discover
          // selected-cell cycles after cycle membership had already been checked.
          try {
            const value = formulaValue(result);
            // Uniform-tail arrays stay undense until the limits have passed.
            if (isReferenceValue(value) || isMultiAreaReferenceValue(value)) void value.values;
            return result;
          } catch (error) {
            // Only recorded resource failures belong to formula settlement.
            // A host result-access failure must still abort the whole command.
            if (fatal === undefined || error !== fatal) throw error;
            return new SpreadsheetError(ErrorType.VALUE);
          }
        };
        let value = run();
        // The evaluator converts thrown errors to spreadsheet values.
        let exceeded = false;
        if (fatal) {
          if (!takeFormulaLimit(before)) throw fatal;
          exceeded = tolerated = true; value = new SpreadsheetError(ErrorType.CALC);
        }
        const member = cycleKeys.has(key);
        if (member && isArrayLikeValue(formulaValue(value))) contested.add(key);
        try { project(location, member && !exceeded ? cycleShaped(formulaValue(value)) : value); }
        catch (error) {
          if (exceeded || error !== fatal || !takeFormulaLimit(before)) throw error;
          exceeded = tolerated = true;
          project(location, new SpreadsheetError(ErrorType.CALC));
        }
        limitLedger?.settle(location.sheetId, location.row, location.col, exceeded);
        if (member && !exceeded && !frozenCycles.has(key)) brokenCycleShapes.push({ location, key, evaluateAgain: ()=>formulaValue(run()) });
        activePath.pop();
        depth--;
        states.set(key, "done");
        closeComponent(key);
        return currentValue(location);
        } finally { if (inherited && fatal === undefined) fatal = inherited; }
      });
      } catch (error) {
        // The scope rethrows a limit it recorded even though this formula's evaluation was completed above.
        if (tolerated && error instanceof CalculationLimitError) return currentValue(location);
        throw error;
      }
    }

    // Did the restart change any cell that a formula outside its scope has read?
    function escapesRestartScope(): boolean {
      if (!restartScope || !firstRun) return false;
      const changed = new Map<string, { top: number; left: number; bottom: number; right: number }>();
      const extent = (editorSet: Map<string, CalculatedProjection>, location: Location) => {
        const cell = editorSet.get(location.sheetId)!.read(location.row, location.col);
        return cell.present && cell.value.spill?.kind === "anchor" ? cell.value.spill : { height: 1, width: 1 };
      };
      for (const key of restartScope) {
        const location = locations.location(key);
        const before = extent(firstRun.editors, location), after = extent(editors, location);
        for (let r = 0; r < Math.max(before.height, after.height); r++) for (let c = 0; c < Math.max(before.width, after.width); c++) {
          const was = firstRun.editors.get(location.sheetId)!.read(location.row + r, location.col + c);
          const is = editors.get(location.sheetId)!.read(location.row + r, location.col + c);
          if (was.present === is.present && (!was.present || equalData(was.value, (is as typeof was).value))) continue;
          const row = location.row + r, col = location.col + c, box = changed.get(location.sheetId);
          changed.set(location.sheetId, box ? { top: Math.min(box.top, row), left: Math.min(box.left, col), bottom: Math.max(box.bottom, row), right: Math.max(box.right, col) }
            : { top: row, left: col, bottom: row, right: col });
        }
      }
      if (!changed.size) return false;
      for (const key of passDirty) {
        if (restartScope.has(key) || !observed.has(key)) continue;
        const reads = observed.get(key)!.finish();
        for (const range of [...reads.values, ...reads.occupancy]) {
          const sheetId = sheetIdsByName.get(range.sheet.toUpperCase()), box = sheetId === undefined ? undefined : changed.get(sheetId);
          if (box && range.top <= box.bottom && range.bottom >= box.top && range.left <= box.right && range.right >= box.left) return true;
        }
      }
      return false;
    }

    function structuredDependencies(references: readonly Immutable<StructuredReferenceNode>[], location: Location) {
      return references.flatMap(reference => {
        charge("maxDependencyEdges");
        const resolved = resolveStructuredReferenceBounds(detachData<StructuredReferenceNode>(reference), {tables, currentSheetId: location.sheetId, currentCell: location});
        if (resolved instanceof SpreadsheetError) return [];
        const sheet = input.sheets[resolved.sheetId]?.name;
        if (!sheet) return [];
        return [{sheet, top: resolved.bounds.topLeft.row, left: resolved.bounds.topLeft.col, bottom: resolved.bounds.bottomRight.row, right: resolved.bounds.bottomRight.col}];
      });
    }
    const { order } = yield* planFormulaOrder({
      locationCodec: locations,
      locations: [...passDirty].map(key => locations.location(key)).filter(location => hasProgram(location))
        .sort((a, b) => a.sheetId.localeCompare(b.sheetId) || a.row - b.row || a.col - b.col), aliases,
      references: location => {
        const direct = documentCoordinates || input.full || !initialFormulaProjection
          ? readStoredDirectReferencesAt(programs[location.sheetId] ?? null, location.row, location.col) : undefined;
        if (direct) return direct;
        const program = readProgram(programs[location.sheetId] ?? null, location.row, location.col);
        if (!program.present || program.value.kind !== "compiled") return [];
        const compiled = readStoredProgramReferences(program.value);
        if (compiled.kind !== "compiled") return [];
        return [...compiled.references, ...structuredDependencies(compiled.structuredReferences, location), ...expandNameDependencies({
          structuredReferences: structuredDependencies, nameFormulas,
          references: compiled.names, names: input.names, location,
          sheetIdForName: name => sheetIdsByName.get(name.toUpperCase()),
          nameForSheetId: id => input.sheets[id]?.name,
          workbookName: input.settings.workbookName, registry: input.registry,
          chargeExpansion: () => charge("maxDependencyEdges"),
        })];
      },
      beginFormula: () => beginFormulaComputation(scopedBudget),
      resolveSheet: name => sheetIdsByName.get(name.toUpperCase()),
      chargeEdge: () => charge("maxDependencyEdges"),
    });
    // The restart calculates only its scope; everything else dirty keeps what the first run left.
    if (restartScope && firstRun) for (const key of passDirty) {
      if (restartScope.has(key)) continue;
      const location = locations.location(key), old = firstRun.editors.get(location.sheetId)!.read(location.row, location.col);
      if (old.present) {
        write(location, old.value);
        if (old.value.spill?.kind === "anchor") {
          const { height, width } = old.value.spill;
          for (let r = 0; r < height; r++) for (let c = 0; c < width; c++) {
            if (!r && !c) continue;
            const target = { ...location, row: location.row + r, col: location.col + c };
            const child = firstRun.editors.get(location.sheetId)!.read(target.row, target.col);
            if (child.present) write(target, child.value);
            projectedAliases.set(locations.key(target), location);
          }
          const previous = requiredGrid[location.sheetId] ?? { rows: 0, cols: 0 };
          requiredGrid[location.sheetId] = { rows: Math.max(previous.rows, location.row + height), cols: Math.max(previous.cols, location.col + width) };
        }
      }
      if (firstRun.observed.has(key)) observed.set(key, firstRun.observed.get(key)!);
      states.set(key, "done");
    }
    // Static references order work; only references actually evaluated establish a cycle.
    for (const location of order) {
      if (++workSinceCheckpoint === 128) { workSinceCheckpoint = 0; yield; }
      calculate(location);
    }
    noteBrokenCycleShapes();
    for (const key of new Set([...aliases.keys(), ...projectedAliases.keys()])) {
      const before = aliases.get(key), after = projectedAliases.get(key);
      if (before && after && locations.key(before) === locations.key(after)) continue;
      const {sheetId, row, col} = locations.location(key);
      selected.invalidate({ sheet: input.sheets[sheetId].name, top: row, bottom: row, left: col, right: col }, false);
    }
    // Flags that do not match the components found (a member reached late, or a seed whose cycle
    // vanished) were read with the wrong blank/#CYCLE! split, so the pass is repeated with the
    // components it found.
    const cyclesAgree = !lateMember && cycleKeys.size - frozenCycles.size === exactCycles.size
      && [...exactCycles.keys()].every(key => cycleKeys.has(key));
    const settledPass = cyclesAgree && !staleRead && passDirtyCount === selected.dirty.size && aliases.size === projectedAliases.size && [...aliases].every(([key, anchor]) => {
      const next = projectedAliases.get(key);
      return next !== undefined && locations.key(anchor) === locations.key(next);
    });
    // The tie-break should make every command settle well inside this bound. If it does not, an edit is
    // rejected (an unsettled result could differ from what a load computes, and the file would not reopen);
    // a load has nothing to reject and publishes the last pass, which is deterministic.
    const outOfPasses = pass > selected.dirty.size + 2 + FREEZE_CYCLES_FROM_PASS + frozenCycles.size;
    if (!settledPass && outOfPasses && !input.full) exceed("maxFormulaEvaluations", "command");
    const stable = settledPass || outOfPasses;
    if (settledPass && restartScope && escapesRestartScope()) {
      // The restart changed cells that a formula outside the scope has read: calculate everything dirty again.
      restartScope = undefined;
      firstRun = undefined;
      frozenCycles.clear();
      pass = -1;
      seededCycles = new Map();
      previousMemberExtents = new Map();
      aliases = new Map([...previousAliases].filter(([, anchor]) => !selected.dirty.has(locations.key(anchor))));
      continue;
    }
    if (settledPass && contested.size && !restarted && !input.full) {
      restarted = true;
      // The second run is what a load of the first run's result would compute: it ranks colliding spills by
      // what that result shows, which is what a reload of it would find in the document.
      claimAliases = new Map(projectedAliases);
      releasedClaims.clear();
      restartScope = new Set([...contested, ...cycleKeys.keys()].filter(key => passDirty.has(key) && hasProgram(locations.location(key))));
      firstRun = { editors, observed, projectedAliases };
      aliases = new Map([...previousAliases].filter(([, anchor]) => !selected.dirty.has(locations.key(anchor))));
      frozenCycles.clear();
      pass = -1;
      seededCycles = new Map();
      previousMemberExtents = new Map();
      continue;
    }
    if (stable) {
      // The pass cannot restart beyond this point. Release evaluation staging
      // before allocating the dependency projection; none of it is published.
      states.clear(); components.clear(); selfReads.clear(); singleReads.clear(); moreReaders.clear();
      componentStack.length = 0; finishedRangeReads.length = 0; activeRangeReads.length = 0; order.length = 0;
      preparedScalars.clear();
      firstRun = undefined;
      discardOtherInitialProjections(editors.values());
      // Finalize once against the original projection. Equal recalculated values
      // cancel provisional deletions and retain the original persistent branches.
      const cells = yield* planFinishedCalculatedCells(editors, initialProjections);
      const readIndexEditor = Object.values(input.previousReadIndex).every(root => root === null)
        && Object.values(input.previousDependencies).every(store => store === null)
        ? activeReadIndex = new InitialReadIndexBuilder(input.previousReadIndex)
        : activeReadIndex = new ReadIndexEditor(input.previousReadIndex);
      const evaluationEditors = new Map(Object.keys(input.sheets).map(id => [id, input.evaluation && !input.replayEvaluations
        ? new FormulaEvaluationEditor(input.previousEvaluations?.[id] ?? null, input.evaluation)
        : new CellEditor<FormulaEvaluationInput>(input.previousEvaluations?.[id] ?? null, new UniformCellCodec<FormulaEvaluationInput>())]));
      for (const id of Object.keys(input.sheets)) dependencyEditors.set(id, new NumericDependencyProjection(input.previousDependencies[id] ?? null));
      const volatileEditors = new Map(Object.keys(input.sheets).map(id => [id, new CellEditor<true>(input.previousVolatileFormulas[id] ?? null, new UniformCellCodec<true>())]));
      const spillEditors = new Map(Object.keys(input.sheets).map(id => [id, new CellEditor<{ readonly height: number; readonly width: number }>(input.previousSpillAnchors[id] ?? null)]));
      const checkpoint = () => {
        if (++workSinceCheckpoint === 128) {workSinceCheckpoint = 0; return true;}
        return false;
      };
      yield* planPrepareCalculationMetadata(locations, passDirty, observed, cells, input.previousDependencies, dependencyEditors, evaluationEditors, spillEditors,
        hasProgram, evaluationAt, checkpoint, readIndexEditor, volatileEditors);
      const dependencies = yield* planFinishedDependencies(dependencyEditors);
      const readIndex = yield* readIndexEditor.planFinish();
      const volatileFormulas: Record<string, CellStore<true>> = {};
      for (const [id, editor] of volatileEditors) volatileFormulas[id] = (yield* editor.planFinishCells());
      const spillAnchors: Record<string, CellStore<{ readonly height: number; readonly width: number }>> = {};
      for (const [id, editor] of spillEditors) spillAnchors[id] = (yield* editor.planFinishCells());
      const formulaEvaluations: Record<string, CellStore<FormulaEvaluationInput>> = {};
      for (const [id, editor] of evaluationEditors) formulaEvaluations[id] = (yield* editor.planFinishCells());
      return Object.freeze({ formulaEvaluations, cells, programs, dependencies, readIndex, volatileFormulas, spillAnchors, requiredGrid });
    }
    const memberExtents = new Map<LocationKey, string>();
    for (const key of exactCycles.keys()) {
      const at = locations.location(key), cell = editors.get(at.sheetId)!.read(at.row, at.col);
      memberExtents.set(key, cell.present && cell.value.spill?.kind === "anchor" ? `${cell.value.spill.height}x${cell.value.spill.width}` : "1x1");
    }
    if (pass >= FREEZE_CYCLES_FROM_PASS) {
      // A frozen formula is not evaluated again, so what it depends on must cover everything that
      // could unfreeze it: the reads of every member of its cycle (editing a partner, or removing it).
      const groupOf = (key: LocationKey) => exactCycles.get(key) ?? seededCycles.get(key)!;
      const known = new Set([...exactCycles.keys(), ...seededCycles.keys()]);
      for (const key of known) {
        // Flipping: member in one pass and not the next, or a member whose spill keeps changing size.
        const flips = exactCycles.has(key) !== seededCycles.has(key) || memberExtents.get(key) !== previousMemberExtents.get(key);
        if (!flips || !observed.has(key)) continue;
        const reads = new CalculationReads();
        for (const member of known) if (groupOf(member) === groupOf(key) && observed.has(member)) reads.merge(observed.get(member)!);
        frozenCycles.set(key, { reads, group: groupOf(key), blocked: blockedSpills.has(key) });
      }
    }
    seededCycles = exactCycles;
    previousMemberExtents = memberExtents;
    aliases = projectedAliases;
  }
  } finally {
    activeReadIndex?.discard();
    for (const editor of dependencyEditors.values()) editor.discard();
    dependencyEditors.clear();
    for (const projection of initialProjections) projection.discard();
    initialProjections.clear(); materializer.clear(); compiler.close();
    for (const codec of programCodecs) codec.close();
  }
}

/** Inline consumer for synchronous preparation and document reconstruction.
 * Resumable consumers retain the same generator; they never restart a partial
 * calculation or expose its unpublished stores. Checkpoints bound ordinary
 * cell loops and dependency traversal, not a single formula evaluation or array sort. */
export function prepareCalculation(input: Parameters<typeof planCalculation>[0]) {
  const plan = planCalculation(input);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}

/** The compiler's closed editor and parse locals must leave the suspended
 * calculation frame once its immutable program store is complete. */
function* planCompiledSheet(previous: CellStore<StoredFormulaProgram>, codec: StoredProgramCodec,
  changes: Iterable<CellChange<AuthoredCell> | {readonly row: number; readonly col: number; readonly source: string}>, compiler: FormulaProgramCompiler, checkpoint: () => boolean,
  onChange: (change: {readonly row: number; readonly col: number}, content: Immutable<AuthoredCell["content"]> | null, hadProgram: boolean) => void):
  Generator<void, CellStore<StoredFormulaProgram>, unknown> {
  const initial = previous === null ? codec.createInitialBuilder() : undefined;
  const editor = initial ? undefined : new CellEditor<StoredFormulaProgram>(previous, codec);
  try {
  for (const change of changes) {
    if (checkpoint()) yield;
    const content = "source" in change ? {kind: "formula" as const, formula: change.source} : change.after.present ? change.after.value.content : null;
    const hadProgram = hasStoredCell(previous, change.row, change.col);
    onChange(change, content, hadProgram);
    if (content?.kind !== "formula") {
      if (initial) initial.delete(change.row, change.col);
      else if (hadProgram) editor!.delete(change.row, change.col);
      continue;
    }
    const program = compiler.compile(getFormulaExpression(content.formula) ?? "");
    if (initial) initial.setCaptured(change.row, change.col, program);
    else editor!.set(change.row, change.col, codec.capturePrepared(program));
  }
  return yield* (initial ? initial.planFinish() : editor!.planFinishCells());
  } finally {initial?.discard();}
}

/** A completed helper frame releases its last loop/editor references before
 * the parent calculation pauses to build other projections. */
function* planFinishedCalculatedCells(editors: Map<string, CalculatedProjection>, initial: Set<InitialCalculatedProjection>):
  Generator<void, Record<string, CellStore<CalculatedCell>>, unknown> {
  const cells: Record<string, CellStore<CalculatedCell>> = {};
  for (const [id, editor] of editors) {
    cells[id] = yield* editor.planFinishCells();
    editors.delete(id);
    if (editor instanceof InitialCalculatedProjection) initial.delete(editor);
  }
  return cells;
}

function* planFinishedDependencies(editors: Map<string, NumericDependencyProjection>):
  Generator<void, Record<string, CellStore<CalculationDependencies>>, unknown> {
  const dependencies: Record<string, CellStore<CalculationDependencies>> = {};
  for (const [sheetId, editor] of editors) {
    dependencies[sheetId] = yield* editor.planFinishCells();
    editors.delete(sheetId);
  }
  return dependencies;
}

function* planPrepareCalculationMetadata(locations: LocationCodec, dirty: ReadonlySet<LocationKey>, observed: Map<LocationKey, CalculationReads>,
  cells: Readonly<Record<string, CellStore<CalculatedCell>>>, previousDependencies: Readonly<Record<string, CellStore<CalculationDependencies>>>,
  dependencyEditors: Map<string, NumericDependencyProjection>,
  evaluationEditors: Map<string, Pick<CellEditor<FormulaEvaluationInput>, "set" | "delete">>,
  spillEditors: Map<string, CellEditor<{readonly height: number; readonly width: number}>>,
  programExists: (location: Location) => boolean, evaluationFor: (location: Location) => Immutable<FormulaEvaluationInput> | undefined,
  checkpoint: () => boolean,
  readIndex: InitialReadIndexBuilder | ReadIndexEditor, volatile: Map<string, CellEditor<true>>): Generator<void, void, unknown> {
  const pending: {owner: {sheetId: string; row: number; col: number}; reads: CalculationReads;
    previous?: TraceToken; editor: NumericDependencyProjection}[] = [];
  let freshReads = 0;
  const flush = function* () {
    let tokens = captureNumericDependencyBatch(pending);
    try {
      for (let index = 0; index < pending.length; index++) {
        if (checkpoint()) yield;
        const {owner, editor, previous} = pending[index], token = tokens[index];
        if (previous === token) continue;
        editor.setTrace(owner.row, owner.col, token);
        if (readIndex instanceof InitialReadIndexBuilder) readIndex.addTrace(token);
        else readIndex.updateTrace(previous, token);
        const target = volatile.get(owner.sheetId)!;
        if (dependencyMetadata(token).functions.some(fn => fn.volatile)) target.set(owner.row, owner.col, true);
        else target.delete(owner.row, owner.col);
      }
    } finally {tokens = []; pending.length = 0; freshReads = 0;}
  };
  try {
  for (const key of dirty) {
    if (checkpoint()) yield;
    const {sheetId, row, col} = locations.location(key);
    const ownsProgram = programExists({sheetId, row, col});
    const evaluationEditor = evaluationEditors.get(sheetId)!;
    if (!ownsProgram) evaluationEditor.delete(row, col);
    else if (observed.has(key)) {
      const evaluation = evaluationFor({sheetId, row, col});
      if (evaluation) evaluationEditor.set(row, col, evaluation);
    }
    const editor = dependencyEditors.get(sheetId)!;
    if (!ownsProgram) {
      const previous = readDependencyTrace(previousDependencies[sheetId] ?? null, row, col);
      editor.delete(row, col);
      if (readIndex instanceof ReadIndexEditor) readIndex.updateTrace(previous, undefined);
      volatile.get(sheetId)!.delete(row, col);
    }
    else {
      const observation = observed.get(key);
      if (observation) {
        const previous = readDependencyTrace(previousDependencies[sheetId] ?? null, row, col);
        const owner = {sheetId, row, col}, reused = reuseNumericDependencyTrace(observation, owner, previous);
        if (!reused || reused !== previous) {
          pending.push({owner, reads: observation, previous, editor});
          if (!reused) for (const kind of ["values", "inputs", "occupancy"] as const) freshReads += observation.numericRanges(kind)?.length ?? 0;
          if (pending.length === 256 || freshReads >= 256) yield* flush();
        }
      }
    }
    observed.delete(key);
    const cell = readStoredCellFields(cells[sheetId], row, col);
    const spill = cell?.(["spill", "kind"]) === "anchor"
      ? {height: cell(["spill", "height"]) as number, width: cell(["spill", "width"]) as number} : undefined;
    const spillEditor = spillEditors.get(sheetId)!;
    if (!spill) spillEditor.delete(row, col);
    else {
      const before = spillEditor.read(row, col);
      const dimensions = { height: spill.height, width: spill.width };
      if (!before.present || !equalData(before.value, dimensions)) spillEditor.set(row, col, dimensions);
    }
  }

  yield* flush();
  } finally {pending.length = 0; freshReads = 0;}

}
