import { createNameFormulaReader } from "./name-formula-reader";
import { createPivotDataResolver } from "./pivot-data-resolver";
import type { AuthoredPivot, CalculatedPivot } from "../model/workbook";
import type { AuthoredName as NamedRange } from "../model/workbook";
import { createEvaluationRandom } from "../internal/evaluation-random";
import { isWorksheetOutlineIndexHidden } from "@msheet/core/worksheet-outline";
import type { WorksheetOutlineGroup } from "@msheet/core/types";
import { ReadIndexEditor, type ReadIndex } from "../internal/read-index";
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
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import {readEnvironmentNumeric} from "../formula-environment";
import { evaluate } from "@msheet/formula/evaluator";
import type { ASTNode, StructuredReferenceNode } from "@msheet/formula/ast";
import { tokenize } from "@msheet/formula/tokenizer";
import { createReferenceValue, isArrayLikeValue, toArrayLikeResult } from "@msheet/formula/reference-value";
import type { FormulaResult } from "@msheet/formula/reference-value";
import { resolveStructuredReferenceBounds, getFormulaExpression, parse, type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { CellEditor, readStoredCell, storedCells, type CellPresence, type CellChange, type CellStore } from "../internal/cell-store";
import { ownData, type Immutable } from "../internal/owned-data";
import { detachData } from "../internal/detach-data";
import { equalData } from "../internal/equal-data";
import type { AuthoredCell, CalculatedCell, WorkbookSettings, FormulaEvaluationInput } from "../model/workbook";
import type { FormulaProgram } from "../model/formula-program";
import { collectFormulaDependencies, planFormulaOrder } from "./formula-order";
import { CalculationLimitError, type CalculationLimits, type CalculationBudget, type CumulativeCalculationLimit, isolateComputation, beginComputation } from "../model/calculation-limits";
import { restoreValue, storeValue } from "../model/value";
import { storeFormulaScalarValue } from "../model/formula-value";
import { doBoundsIntersect, isCoordInBounds, normalizeBounds } from "@msheet/core/bounds";
import type { GeneratedCell, GeneratedSheet } from "../model/generated-sheet";

export interface CalculationSheet {
  readonly rowGroups?: readonly Immutable<WorksheetOutlineGroup>[];
  readonly hiddenRows?: Readonly<Record<number, boolean>>;
  readonly name: string;
  readonly cells: CellStore<AuthoredCell>;
  readonly merges: Readonly<Record<string, Immutable<MergeRegion>>>;
}

interface Location { sheetId: string; row: number; col: number }
const locationKey = (location: Location) => JSON.stringify([location.sheetId, location.row, location.col]);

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
  readonly visibilityChanged?: boolean;
  readonly previousCells: Readonly<Record<string, CellStore<CalculatedCell>>>;
  readonly previousVolatileFormulas: Readonly<Record<string, CellStore<true>>>;
  readonly previousSpillAnchors: Readonly<Record<string, CellStore<{ readonly height: number; readonly width: number }>>>;
  readonly previousReadIndex: ReadIndex;
  readonly previousDependencies: Readonly<Record<string, CellStore<CalculationDependencies>>>;
  readonly previousPrograms: Readonly<Record<string, CellStore<FormulaProgram>>>;
  readonly generated?: Readonly<Record<string, Immutable<GeneratedSheet>>>;
  readonly previousGenerated?: Readonly<Record<string, Immutable<GeneratedSheet>>>;
  readonly changes: Readonly<Record<string, Iterable<CellChange<AuthoredCell>>>>;
  /** Dispatcher-proven empty authored bases or complete removals. */
  readonly initialLiteralProjectionSheets?: readonly string[];
  readonly settings: Immutable<WorkbookSettings>;
  readonly registry: FormulaFunctionRegistryReadView;
  readonly now: Date;
  readonly createRandomSource?: (sheetId: string, row: number, col: number) => () => number;
  readonly limits: CalculationLimits;
  readonly budget: CalculationBudget;
  readonly full: boolean;
  /** Follow-up derivation may retain unrelated volatile values already evaluated
   * for this command. Dependency-invalidated volatile formulas still rerun. */
  readonly includeVolatile?: boolean;
}) {
  function evaluationAt(location: Location) {
    if (!input.replayEvaluations) return input.evaluation;
    const retained = readStoredCell(input.replayEvaluations[location.sheetId] ?? null, location.row, location.col);
    if (!retained.present) throw new TypeError("Missing retained formula evaluation input.");
    return retained.value;
  }
  let depth = 0;
  let fatal: Error | undefined;
  function exceed(limit: keyof CalculationLimits): never { fatal ??= new CalculationLimitError(limit); throw fatal; }
  function charge(limit: CumulativeCalculationLimit, amount = 1): void {
    try { input.budget.charge(limit, amount); }
    catch (error) {
      if (error instanceof CalculationLimitError) fatal ??= error;
      throw error;
    }
  }
  charge("maxMaterializedCells", Object.values(input.tables ?? {}).reduce((count, table) => count + 1 + table.columns.length, 0));
  const tables = detachData<Record<string, SpreadsheetTable>>(input.tables ?? {});
  const programs = { ...input.previousPrograms };
  const selected = createDirtyFormulaSelection({ volatileFormulas: input.includeVolatile === false ? {} : input.previousVolatileFormulas,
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
  let literalEditors = Object.values(input.previousPrograms).every(store => store === null)
    ? new Map(Object.keys(input.sheets).map(id => [id, new CellEditor<CalculatedCell>(input.previousCells[id] ?? null)])) : undefined;
  const initialLiteralSheets = new Set(input.initialLiteralProjectionSheets ?? []);
  let workSinceCheckpoint = 0;
  for (const [sheetId, changes] of Object.entries(input.changes)) {
    const editor = new CellEditor<FormulaProgram>(programs[sheetId] ?? null);
    for (const change of changes) {
      if (++workSinceCheckpoint === 128) { workSinceCheckpoint = 0; yield; }
      const content = change.after.present ? change.after.value.content : null;
      const hadProgram = readStoredCell(input.previousPrograms[sheetId] ?? null, change.row, change.col).present;
      // Every authored edit invalidates readers, including input-only changes.
      // Only current or removed formulas need formula lifecycle cleanup.
      if (content?.kind === "formula" || hadProgram) selected.include({sheetId, row: change.row, col: change.col});
      selected.invalidate({sheet: input.sheets[sheetId].name, top: change.row, bottom: change.row, left: change.col, right: change.col}, true);
      if (content?.kind === "formula") literalEditors = undefined;
      if (literalEditors && !initialLiteralSheets.has(sheetId)) {
        const projection = literalEditors.get(sheetId)!;
        if (content?.kind === "literal") projection.set(change.row, change.col, literalProjection(content));
        else projection.delete(change.row, change.col);
      }
      if (content?.kind !== "formula") { if (hadProgram) editor.delete(change.row, change.col); continue; }
      let program: FormulaProgram;
      try {
        const ast = parse(tokenize(getFormulaExpression(content.formula) ?? "", {decimalSeparator: "."}), { functionRegistry: input.registry });
        program = { kind: "compiled", ast, ...collectFormulaDependencies(ast) };
      } catch (error) {
        program = { kind: "invalid", message: error instanceof Error ? error.message : "Invalid formula." };
      }
      editor.set(change.row, change.col, program);
    }
    programs[sheetId] = (yield* editor.planFinishCells());
  }

  // Program roots are immutable after compilation; keep lookups local to this preparation.
  const programCache = new Map<string, CellPresence<FormulaProgram>>();
  function programAt(location: Location, key = locationKey(location)) {
    let program = programCache.get(key);
    if (!program) {
      program = readStoredCell(programs[location.sheetId] ?? null, location.row, location.col);
      programCache.set(key, program);
    }
    return program;
  }

  const nameFormulas = createNameFormulaReader(input.budget, input.registry);
  const resolvePivotData = createPivotDataResolver(input.pivots ?? {}, input.pivotResults ?? {}, input.budget, input.settings.locale, readEnvironmentNumeric(input.registry));
  const sheetIdsByName = new Map(Object.entries(input.sheets).map(([id, sheet]) => [sheet.name.toUpperCase(), id]));
  const previousAliases = new Map<string, Location>();
  for (const [sheetId, store] of Object.entries(input.previousSpillAnchors)) for (const [row, col, spill] of storedCells(store)) {
    for (let r = 0; r < spill.height; r++) for (let c = 0; c < spill.width; c++) {
      if (r || c) previousAliases.set(locationKey({ sheetId, row: row + r, col: col + c }), { sheetId, row, col });
    }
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
  if (input.full) for (const [sheetId, store] of Object.entries(programs)) for (const [row, col] of storedCells(store)) {
    if (++workSinceCheckpoint === 128) { workSinceCheckpoint = 0; yield; }
    selected.include({ sheetId, row, col });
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
    const clean = new Map<string, CellEditor<CalculatedCell>>();
    for (const sheetId of Object.keys(input.sheets)) clean.set(sheetId, new CellEditor(input.previousCells[sheetId] ?? null));
    // Clear only the previous formula projection, including removed formulas.
    for (const key of selected.dirty) {
      if (++workSinceCheckpoint === 128) { workSinceCheckpoint = 0; yield; }
      const [sheetId, row, col] = JSON.parse(key) as [string, number, number];
      if (!readStoredCell(input.previousPrograms[sheetId] ?? null, row, col).present) continue;
      const editor = clean.get(sheetId);
      if (!editor) continue;
      const previous = editor.read(row, col);
      if (previous.present && previous.value.spill?.kind === "anchor") {
        for (let r = 0; r < previous.value.spill.height; r++) for (let c = 0; c < previous.value.spill.width; c++) {
          if (++workSinceCheckpoint === 128) { workSinceCheckpoint = 0; yield; }
          editor.delete(row + r, col + c);
        }
      } else editor.delete(row, col);
    }
    for (const [sheetId, changes] of Object.entries(input.changes)) {
      const editor = clean.get(sheetId)!;
      for (const change of changes) {
        if (++workSinceCheckpoint === 128) { workSinceCheckpoint = 0; yield; }
        if (change.after.present && change.after.value.content.kind === "literal") {
          editor.set(change.row, change.col, literalProjection(change.after.value.content));
        } else editor.delete(change.row, change.col);
      }
    }
    return clean;
  }
  let aliases = previousAliases;
  // Once evaluation proves a cycle, removing its failed spill must not make
  // the next topology pass forget the dependency and oscillate indefinitely.
  const cycleKeys = new Set<string>();
  // Cycle diagnoses survive topology passes; so must the reads proving them.
  const cycleReads = new Map<string, CalculationReads>();
  for (let pass = 0; pass <= selected.dirty.size + 1; pass++) {
    const passDirty = new Set(selected.dirty);
    const passDirtyCount = passDirty.size;
    const editors = yield* cleanProjection();
    const states = new Map<string, "evaluating" | "done">();
    const activePath: string[] = [];
    const observed = new Map<string, CalculationReads>();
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
    const singleReads = new Set<string>();
    type ReadRect = { sheetId: string; top: number; left: number; bottom: number; right: number };
    const finishedRangeReads: ReadRect[] = [];
    const activeRangeReads: (ReadRect & { cursor: number })[] = [];
    const projectedAliases = new Map([...previousAliases].filter(([, anchor]) => !selected.dirty.has(locationKey(anchor))));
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
      const value = editors.get(location.sheetId)!.read(location.row, location.col);
      return value.present ? restoreValue(value.value.value) : null;
    }

    function read(sheet: string, row: number, col: number, record = true): CellValue {
      if (record) collector()?.range("values", { sheet, top: row, left: col, bottom: row, right: col });
      charge("maxCellReads");
      const sheetId = sheetIdsByName.get(sheet.toUpperCase());
      if (!sheetId || !Number.isSafeInteger(row) || row < 0 || !Number.isSafeInteger(col) || col < 0) return new SpreadsheetError(ErrorType.REF);
      const location = { sheetId, row, col };
      const key = locationKey(location);
      if (programAt(location, key).present) return calculate(location);
      // The first pass has no spill map of its own: the previous version's range
      // of a re-evaluated anchor is stale, so an anchor's old result must not
      // feed (or cycle through) its own new evaluation.
      const anchor = projectedAliases.get(key) ?? (pass > 0 ? aliases.get(key) : undefined);
      if (anchor) {
        // A cell inside a spill depends on the cell that owns it: editing the anchor
        // must revisit readers even when the new spill no longer covers this cell.
        collector()?.range("values", { sheet: input.sheets[anchor.sheetId].name, top: anchor.row, left: anchor.col, bottom: anchor.row, right: anchor.col });
        calculate(anchor);
        if (cycleKeys.has(locationKey(anchor))) return new SpreadsheetError(ErrorType.CYCLE);
      }
      if (record) singleReads.add(key);
      return currentValue(location);
    }

    function project(location: Location, result: FormulaResult): void {
      if (!isArrayLikeValue(result)) {
        write(location, {value: storeFormulaScalarValue(result)}); return;
      }
      const array = toArrayLikeResult(result);
      if (!Number.isSafeInteger(array.height) || array.height < 1 || !Number.isSafeInteger(array.width) || array.width < 1
        || !Number.isSafeInteger(location.row + array.height) || !Number.isSafeInteger(location.col + array.width)) {
        write(location, {value: storeValue(new SpreadsheetError(ErrorType.VALUE))}); return;
      }
      if (array.height > input.limits.maxArrayCells / array.width) exceed("maxArrayCells");
      charge("maxMaterializedCells", array.height * array.width);
      const sheet = input.sheets[location.sheetId];
      let values;
      try {
        values = Array.from({ length: array.height }, (_, row) => {
          const source = array.values[row];
          if (source !== undefined && !Array.isArray(source)) throw new TypeError("Invalid formula array row.");
          return Array.from({ length: array.width }, (_, col) => storeValue(source?.[col] ?? null));
        });
      } catch (error) {
        if (!(error instanceof TypeError)) throw error;
        write(location, {value: storeValue(new SpreadsheetError(ErrorType.VALUE))}); return;
      }
      if (array.height === 1 && array.width === 1) { write(location, { value: values[0][0] }); return; }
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
      let blocked = false;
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
      for (let row = 0; row < array.height && !blocked; row++) for (let col = 0; col < array.width && !blocked; col++) {
        if (!row && !col) continue;
        const target = { ...location, row: location.row + row, col: location.col + col };
        charge("maxCellReads");
        const authored = readStoredCell(sheet.cells, target.row, target.col);
        if (authored.present && (authored.value.content.kind === "formula"
          || authored.value.content.input.trim() !== "" || authored.value.content.value !== null)) blocked = true;
        if (projectedAliases.has(locationKey(target))) blocked = true;
      }
      if (blocked) { write(location, { value: storeValue(new SpreadsheetError(ErrorType.SPILL)) }); return; }
      if (!staleRead) staleRead = spillLandsOnRead(location, array.height, array.width);
      for (let row = 0; row < array.height; row++) for (let col = 0; col < array.width; col++) {
        const target = { ...location, row: location.row + row, col: location.col + col };
        write(target, { value: values[row][col], spill: !row && !col
          ? { kind: "anchor", height: array.height, width: array.width }
          : { kind: "child", anchor: { row: location.row, col: location.col } } });
        if (row || col) projectedAliases.set(locationKey(target), location);
      }
      const previous = requiredGrid[location.sheetId] ?? { rows: 0, cols: 0 };
      requiredGrid[location.sheetId] = {
        rows: Math.max(previous.rows, location.row + array.height), cols: Math.max(previous.cols, location.col + array.width),
      };
    }

    // Did any read of the spill's non-anchor cells already happen in this pass?
    function spillLandsOnRead(anchor: Location, height: number, width: number): boolean {
      const bottom = anchor.row + height - 1, right = anchor.col + width - 1;
      if (singleReads.size) for (let r = 0; r < height; r++) for (let c = 0; c < width; c++) {
        if ((r || c) && singleReads.has(locationKey({ sheetId: anchor.sheetId, row: anchor.row + r, col: anchor.col + c }))) return true;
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
        if (hit && !(hit.cells === 1 && hit.top === anchor.row && hit.left === anchor.col)) return true;
      }
      for (const rect of activeRangeReads) {
        const hit = overlap(rect);
        if (!hit || (hit.cells === 1 && hit.top === anchor.row && hit.left === anchor.col)) continue;
        // Only cells before the cursor (row-major) were read already.
        if ((hit.top - rect.top) * (rect.right - rect.left + 1) + hit.left - rect.left < rect.cursor) return true;
      }
      return false;
    }

    function getRangeValues(sheet: string, startRow: number, startCol: number, endRow: number, endCol: number): CellValue[][] {
      collector()?.range("values", { sheet, top: startRow, left: startCol, bottom: endRow, right: endCol });
      const height = endRow - startRow + 1, width = endCol - startCol + 1;
      if (![startRow, startCol, endRow, endCol].every(n => Number.isSafeInteger(n) && n >= 0)
        || height < 1 || width < 1 || height > input.limits.maxArrayCells / width) exceed("maxArrayCells");
      if (height > input.budget.remaining("maxCellReads") / width) exceed("maxCellReads");
      charge("maxMaterializedCells", height * width);
      const values: CellValue[][] = [];
      const sheetId = sheetIdsByName.get(sheet.toUpperCase());
      const active = sheetId === undefined ? undefined : { sheetId, top: startRow, left: startCol, bottom: endRow, right: endCol, cursor: 0 };
      if (active) activeRangeReads.push(active);
      try {
        for (let row = startRow; row <= endRow; row++) {
          const line: CellValue[] = [];
          for (let col = startCol; col <= endCol; col++) {
            if (active) active.cursor = (row - startRow) * width + col - startCol;
            line.push(read(sheet, row, col, false));
          }
          values.push(line);
        }
      } finally { if (active) activeRangeReads.pop(); }
      if (active) finishedRangeReads.push(active);
      return values;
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
        if (error instanceof Error) fatal ??= error;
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
          ...input.settings, numeric: readEnvironmentNumeric(input.registry), currentSheet: input.sheets[location.sheetId].name,
          currentCell: { row: location.row, col: location.col }, now: new Date(input.replayEvaluations ? evaluationAt(evaluationLocation)!.time : input.now.getTime()), functionRegistry: trackedRegistry,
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
          },
          getCellValue: read,
          resolvePivotData: request => {
            const {sheet, row, col} = request.pivotTable;
            collector()?.function("getpivotdata", input.registry.getFunctionDefinition("getpivotdata")?.volatile ?? false);
            collector()?.range("values", {sheet, top: row, bottom: row, left: col, right: col});
            charge("maxDependencyEdges");
            const sheetId = sheetIdsByName.get(sheet.toUpperCase());
            try { return sheetId ? resolvePivotData(sheetId, row, col, {dataField: request.dataField, items: request.items}) : new SpreadsheetError(ErrorType.REF); }
            catch (error) { if (error instanceof Error) fatal ??= error; throw error; }
          },
          getCellInput: (sheet, row, col) => {
            collector()?.range("inputs", { sheet, top: row, left: col, bottom: row, right: col });
            charge("maxCellReads");
            const sheetId = sheetIdsByName.get(sheet.toUpperCase());
            if (!sheetId || !Number.isSafeInteger(row) || row < 0 || !Number.isSafeInteger(col) || col < 0) return null;
            const cell = readStoredCell<AuthoredCell>(input.sheets[sheetId].cells, row, col);
            return cell.present ? cell.value.content.kind === "formula" ? cell.value.content.formula : cell.value.content.input : null;
          },
        getRangeValues,
          isRowFiltered(sheet, row) {
            charge("maxCellReads"); charge("maxDependencyEdges");
            collector()?.visibility(sheet, row, "filtered");
            const id = sheetIdsByName.get(sheet.toUpperCase());
            return id !== undefined && input.filteredRows?.[id]?.[row] === true;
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
          resolveStructuredReference(this: EvalContext, reference) {
            const sheetId = sheetIdsByName.get(this.currentSheet.toUpperCase())!;
            collector()?.table(reference.tableName, sheetId);
            charge("maxDependencyEdges");
            const resolved = resolveStructuredReferenceBounds(reference, {tables, currentSheetId: sheetId, currentCell: this.currentCell});
            if (resolved instanceof SpreadsheetError) return resolved;
            const sheet = input.sheets[resolved.sheetId]?.name;
            if (!sheet) return new SpreadsheetError(ErrorType.REF);
            const {topLeft, bottomRight} = resolved.bounds;
            return createReferenceValue({sheet, startRow: topLeft.row, startCol: topLeft.col,
              height: bottomRight.row - topLeft.row + 1, width: bottomRight.col - topLeft.col + 1,
              values: getRangeValues(sheet, topLeft.row, topLeft.col, bottomRight.row, bottomRight.col)});
          },
          resolveDefinedName(this: EvalContext, name: string, qualifier?: string) {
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
              if (++depth > input.limits.maxDynamicDepth) exceed("maxDynamicDepth");
              charge("maxFormulaEvaluations");
              activeNames.add(key);
              try {
                const result = evaluate(expression.node, makeContext(expression.location, evaluationLocation));
                // undefined means "name not found" to the domain evaluator;
                // a resolved definition returning it is instead an invalid value.
                return result === undefined ? new SpreadsheetError(ErrorType.VALUE) : result;
              }
              finally { activeNames.delete(key); depth--; }
            }
            const sheet = input.sheets[defined.sheetId].name;
            return createReferenceValue({ sheet, startRow: defined.start.row, startCol: defined.start.col,
              height: defined.end.row - defined.start.row + 1, width: defined.end.col - defined.start.col + 1,
              values: getRangeValues(sheet, defined.start.row, defined.start.col, defined.end.row, defined.end.col) });
          },
          resolveDefinedNameExpression(this: EvalContext, name: string, qualifier?: string) {
            const callerSheetId = sheetIdsByName.get(this.currentSheet.toUpperCase())!;
            collector()?.name(name, qualifier, callerSheetId);
            const defined = resolveStoredName(input.names, name, callerSheetId, qualifier,
              name => sheetIdsByName.get(name.toUpperCase()), input.settings.workbookName);
            if (!defined?.refersTo || defined.referenceError) return undefined;
            let parent = Object.getPrototypeOf(this);
            while (parent && !expressionDepth.has(parent)) parent = Object.getPrototypeOf(parent);
            const currentDepth = (parent ? expressionDepth.get(parent)! : 0) + 1;
            if (currentDepth > input.limits.maxDynamicDepth) exceed("maxDynamicDepth");
            expressionDepth.set(this, currentDepth);
            charge("maxFormulaEvaluations");
            const expression = nameExpression(defined, this);
            return expression ? { node: expression.node, currentSheet: input.sheets[expression.location.sheetId].name,
              currentCell: { row: expression.location.row, col: expression.location.col } } : undefined;
          },
        };
    }

    function calculate(location: Location): CellValue {
      const key = locationKey(location);
      if (!passDirty.has(key)) return currentValue(location);
      if (states.get(key) === "done") return currentValue(location);
      if (states.get(key) === "evaluating") {
        for (let index = activePath.indexOf(key); index < activePath.length; index++) {
          const participant = activePath[index];
          cycleKeys.add(participant);
          cycleReads.set(participant, observed.get(participant)!);
        }
        return new SpreadsheetError(ErrorType.CYCLE);
      }
      if (cycleKeys.has(key)) {
        observed.set(key, cycleReads.get(key)!);
        write(location, { value: storeValue(new SpreadsheetError(ErrorType.CYCLE)) });
        states.set(key, "done");
        return currentValue(location);
      }
      const program = programAt(location, key);
      if (!program.present) return currentValue(location);
      // Document loading meters each formula as its own computation; edits keep
      // one cumulative budget for the command. Dependencies opened while reading
      // get their own scope, so this one covers only this formula's work.
      return isolateComputation(input.budget, () => {
        if (++depth > input.limits.maxDynamicDepth) exceed("maxDynamicDepth");
        charge("maxFormulaEvaluations");
        states.set(key, "evaluating");
        observed.set(key, new CalculationReads());
        activePath.push(key);
        const value = program.value.kind === "invalid"
          ? new SpreadsheetError(ErrorType.NAME, program.value.message)
          // Eligibility excludes all paths that expose AST nodes to extensions.
          : evaluate(program.value.canEvaluateOwnedAst ? program.value.ast as ASTNode
            : detachData<ASTNode>(program.value.ast), makeContext(location));
        if (fatal) throw fatal; // The evaluator converts thrown errors to spreadsheet values.
        project(location, cycleKeys.has(key) ? new SpreadsheetError(ErrorType.CYCLE) : value);
        activePath.pop();
        depth--;
        states.set(key, "done");
        return currentValue(location);
      });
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
      locations: [...passDirty].map(key => {
        const [sheetId, row, col] = JSON.parse(key) as [string, number, number];
        return { sheetId, row, col };
      }).filter(location => programAt(location).present)
        .sort((a, b) => a.sheetId.localeCompare(b.sheetId) || a.row - b.row || a.col - b.col), aliases,
      references: location => {
        const program = programAt(location);
        if (!program.present || program.value.kind !== "compiled") return [];
        const compiled = program.value;
        return [...compiled.references, ...structuredDependencies(compiled.structuredReferences, location), ...expandNameDependencies({
          structuredReferences: structuredDependencies, nameFormulas,
          references: compiled.names, names: input.names, location,
          sheetIdForName: name => sheetIdsByName.get(name.toUpperCase()),
          nameForSheetId: id => input.sheets[id]?.name,
          workbookName: input.settings.workbookName, registry: input.registry,
          chargeExpansion: () => charge("maxDependencyEdges"),
        })];
      },
      beginFormula: () => beginComputation(input.budget),
      resolveSheet: name => sheetIdsByName.get(name.toUpperCase()),
      chargeEdge: () => charge("maxDependencyEdges"),
    });
    // Static references order work; only references actually evaluated establish a cycle.
    for (const location of order) {
      if (++workSinceCheckpoint === 128) { workSinceCheckpoint = 0; yield; }
      calculate(location);
    }
    for (const key of new Set([...aliases.keys(), ...projectedAliases.keys()])) {
      const before = aliases.get(key), after = projectedAliases.get(key);
      if (before && after && locationKey(before) === locationKey(after)) continue;
      const [sheetId, row, col] = JSON.parse(key) as [string, number, number];
      selected.invalidate({ sheet: input.sheets[sheetId].name, top: row, bottom: row, left: col, right: col }, false);
    }
    const stable = !staleRead && passDirtyCount === selected.dirty.size && aliases.size === projectedAliases.size && [...aliases].every(([key, anchor]) => {
      const next = projectedAliases.get(key);
      return next !== undefined && locationKey(anchor) === locationKey(next);
    });
    if (stable) {
      // Finalize once against the original projection. Equal recalculated values
      // cancel provisional deletions and retain the original persistent branches.
      const cells: Record<string, CellStore<CalculatedCell>> = {};
      for (const [id, editor] of editors) cells[id] = (yield* editor.planFinishCells());
      const readIndexEditor = new ReadIndexEditor(input.previousReadIndex);
      const evaluationEditors = new Map(Object.keys(input.sheets).map(id => [id, input.evaluation && !input.replayEvaluations
        ? new FormulaEvaluationEditor(input.previousEvaluations?.[id] ?? null, input.evaluation)
        : new CellEditor<FormulaEvaluationInput>(input.previousEvaluations?.[id] ?? null)]));
      const dependencyEditors = new Map(Object.keys(input.sheets).map(id => [id, new CellEditor<CalculationDependencies>(input.previousDependencies[id] ?? null)]));
      const volatileEditors = new Map(Object.keys(input.sheets).map(id => [id, new CellEditor<true>(input.previousVolatileFormulas[id] ?? null)]));
      const spillEditors = new Map(Object.keys(input.sheets).map(id => [id, new CellEditor<{ readonly height: number; readonly width: number }>(input.previousSpillAnchors[id] ?? null)]));
      for (const key of passDirty) {
        if (++workSinceCheckpoint === 128) { workSinceCheckpoint = 0; yield; }
        const [sheetId, row, col] = JSON.parse(key) as [string, number, number];
        const hasProgram = programAt({sheetId, row, col}, key).present;
        const evaluationEditor = evaluationEditors.get(sheetId)!;
        if (!hasProgram) evaluationEditor.delete(row, col);
        else if (observed.has(key)) {
          const evaluation = evaluationAt({sheetId, row, col});
          if (evaluation) evaluationEditor.set(row, col, evaluation);
        }
        const editor = dependencyEditors.get(sheetId)!;
        if (!hasProgram) editor.delete(row, col);
        else {
          const observation = observed.get(key);
          if (observation) {
            const previous = editor.read(row, col);
            const reads = observation.finish(previous.present ? previous.value : undefined);
            if (!previous.present || reads !== previous.value) editor.set(row, col, reads);
          }
        }
        const cell = readStoredCell<CalculatedCell>(cells[sheetId], row, col);
        const spill = cell.present && cell.value.spill?.kind === "anchor" ? cell.value.spill : undefined;
        const spillEditor = spillEditors.get(sheetId)!;
        if (!spill) spillEditor.delete(row, col);
        else {
          const before = spillEditor.read(row, col);
          const dimensions = { height: spill.height, width: spill.width };
          if (!before.present || !equalData(before.value, dimensions)) spillEditor.set(row, col, dimensions);
        }
      }
      const dependencies: Record<string, CellStore<CalculationDependencies>> = {};
      for (const [sheetId, editor] of dependencyEditors) {
        const finished = yield* editor.planFinish();
        for (const change of finished.changes) {
          if (++workSinceCheckpoint === 128) { workSinceCheckpoint = 0; yield; }
          readIndexEditor.update({ sheetId, row: change.row, col: change.col },
            change.before.present ? change.before.value : undefined, change.after.present ? change.after.value : undefined);
          const volatile = volatileEditors.get(sheetId)!;
          if (change.after.present && change.after.value.functions.some(fn => fn.volatile)) volatile.set(change.row, change.col, true);
          else volatile.delete(change.row, change.col);
        }
        dependencies[sheetId] = finished.cells;
      }
      const readIndex = yield* readIndexEditor.planFinish();
      const volatileFormulas: Record<string, CellStore<true>> = {};
      for (const [id, editor] of volatileEditors) volatileFormulas[id] = (yield* editor.planFinishCells());
      const spillAnchors: Record<string, CellStore<{ readonly height: number; readonly width: number }>> = {};
      for (const [id, editor] of spillEditors) spillAnchors[id] = (yield* editor.planFinishCells());
      const formulaEvaluations: Record<string, CellStore<FormulaEvaluationInput>> = {};
      for (const [id, editor] of evaluationEditors) formulaEvaluations[id] = (yield* editor.planFinishCells());
      return Object.freeze({ formulaEvaluations, cells, programs, dependencies, readIndex, volatileFormulas, spillAnchors, requiredGrid });
    }
    aliases = projectedAliases;
  }
  throw new Error("Formula spill dependencies did not stabilize.");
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
