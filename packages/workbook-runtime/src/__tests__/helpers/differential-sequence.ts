import {filterBody} from "../../features/filter-snapshot-rows";
import {CalculationLimitError} from "../../model/calculation-limits";
import {WHOLE_AXIS_END} from "@msheet/core/cell-address";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import type {CalculationLimits} from "../../model/calculation-limits";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookHistoryChange, type WorkbookRuntime} from "../../index";

/**
 * Seeded differential command-sequence harness. Public runtime API only.
 *
 * A seed generates a list of steps (public commands plus undo/redo). After every
 * committed step the document is exported, strictly loaded (load already rejects
 * saved results that differ from recomputed ones) and compared with the live
 * document, so an incremental-vs-rebuild divergence is reported at the step that
 * caused it. After the sequence, undoing everything must equal the initial
 * version and redoing everything must equal the final version.
 *
 * Extension point (second run): add a family to `FAMILIES` with a generator in
 * `GENERATORS` (names, tables, sheet add/rename/delete). Nothing else changes.
 */
export type HarnessStep = (WorkbookCommand & {
  /** Resolve clipboard contents from the version reached during replay. */
  readonly captureAxis?: true;
  /** Placement for a copy step resolved to a captured range.paste at replay. */
  readonly targetPlacement?: Extract<WorkbookCommand, {kind: "range.paste"}>["targetPlacement"];
  readonly captureSource?: {readonly sheetId: string; readonly coord: {readonly row: number; readonly col: number}};
}) | {readonly kind: "@undo"} | {readonly kind: "@redo"};
export type HarnessFamily = "filter" | "write" | "formula" | "spill" | "structure" | "move" | "sort" | "history" | "format" | "clearFormat" | "wholeAxisClear" | "wholeAxisFormat" | "wholeAxisCopy" | "wholeAxisMove" | "copy" | "fill" | "autofill" | "paste-special" | "worksheetCF" | "worksheetDV" | "worksheetFormulaCF" | "worksheetFormulaDV";
export const FAMILIES: readonly HarnessFamily[] = ["write", "formula", "spill", "structure", "move", "sort", "history", "copy", "fill", "autofill", "paste-special", "filter"];

export interface HarnessFailure {readonly stepIndex: number; readonly step: HarnessStep | "final-undo" | "final-redo"; readonly reason: string}
export interface HarnessConfig {
  /** Literal oracle for a generated fixture whose Reapply steps share one expected snapshot. */
  readonly expectedReapplyHiddenRows?: Readonly<Record<number, true>>;
  readonly rows: number; readonly cols: number; readonly sheets: number; readonly length: number;
  /** Seed sparse row and column formats for explicit-default command sequences. */
  readonly authoredAxes?: boolean;
  /** Host calculation limits for the run, the strict reloads included (the low-limit variant). */
  readonly calculationLimits?: Partial<CalculationLimits>;
}
/** What a run observed, filled in when the caller asks. */
export interface HarnessStats {
  /** Committed steps whose strict reload counted at least one formula over a calculation limit. */
  committedWithResourceError: number;
  /** Committed versions containing an authored explicit-default cell format. */
  committedWithExplicitDefault?: number;
}

export function mulberry32(seed: number): () => number {
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let t = state;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

const SHEET_NAMES = ["Sheet1", "Sheet2", "Sheet3"];
const column = (index: number): string => String.fromCharCode(65 + index);
const a1 = (row: number, col: number): string => `${column(col)}${row + 1}`;

export function configFor(seed: number): HarnessConfig {
  const random = mulberry32(seed ^ 0x9e3779b9);
  return {rows: 30, cols: 12, sheets: 1 + Math.floor(random() * 3), length: 20 + Math.floor(random() * 41)};
}

export function generateSteps(seed: number, config: HarnessConfig, families: readonly HarnessFamily[] = FAMILIES): HarnessStep[] {
  const random = mulberry32(seed);
  const int = (n: number): number => Math.floor(random() * n);
  const pick = <T>(items: readonly T[]): T => items[int(items.length)];
  // Activity is concentrated in the top-left so ranges, formulas and moves collide.
  const hotRows = 14, hotCols = 6;
  const sheetId = (): string => `sheet-${1 + int(config.sheets)}`;
  const cell = () => ({row: int(hotRows), col: int(hotCols)});
  const range = () => {
    const a = cell(), b = cell();
    return {start: {row: Math.min(a.row, b.row), col: Math.min(a.col, b.col)}, end: {row: Math.max(a.row, b.row), col: Math.max(a.col, b.col)}};
  };
  const rangeText = (): string => { const r = range(); return `${a1(r.start.row, r.start.col)}:${a1(r.end.row, r.end.col)}`; };
  const ref = (): string => { const c = cell(); return (config.sheets > 1 && random() < 0.3 ? `${pick(SHEET_NAMES.slice(0, config.sheets))}!` : "") + a1(c.row, c.col); };
  const write = (input: string, interpretation?: "text"): WorkbookCommand => {
    const c = cell();
    return {kind: "cells.write", sheetId: sheetId(), writes: [{...c, input, ...(interpretation ? {interpretation} : {})}]};
  };
  const literal = (): string => pick([
    () => String(int(100)), () => String(-int(50) / 4), () => pick(["alpha", "beta", "gamma", "delta"]), () => pick(["TRUE", "FALSE"]),
    () => `2024-0${1 + int(9)}-1${int(9)}`, () => "", () => `${int(9)}.${int(99)}E2`, () => "#N/A", () => "'quoted", () => " padded ",
  ])();
  const ruleCoverage = () => {
    const rows = random() < 0.5, edge = random() < 0.5;
    const first = int(rows ? hotRows : hotCols), start = edge ? 1 + int(8) : 0;
    return {start: {row: rows ? first : start, col: rows ? start : first},
      end: {row: rows ? first : WHOLE_AXIS_END.row, col: rows ? WHOLE_AXIS_END.col : first}};
  };
  const GENERATORS: Record<Exclude<HarnessFamily, "history">, () => HarnessStep> = {
    worksheetFormulaCF: () => {
      const id = sheetId(), range = ruleCoverage();
      return {kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [range],
        condition: {type: "formula", formula: `=${a1(range.start.row, range.start.col)}>5`}, format: {bold: true}}};
    },
    worksheetFormulaDV: () => {
      const id = sheetId(), range = ruleCoverage();
      return {kind: "dataValidation.create", sheetId: id, definition: {ranges: [range],
        condition: {kind: "customFormula", formula: `=${a1(range.start.row, range.start.col)}>5`, formulaAnchor: range.start},
        allowBlank: true, invalidBehavior: "warn"}};
    },
    worksheetCF: () => ({kind: "conditionalFormat.create", sheetId: sheetId(), definition: {ranges: [ruleCoverage()],
      condition: pick([
        {type: "cellValue", operator: "greaterThan", value: 5},
        {type: "rankedValues", direction: "top", mode: "count", value: 10},
        {type: "averageValues", operator: "aboveAverage"},
        {type: "duplicateValues", operator: "duplicate"},
        {type: "colorScale", minColor: "#ff0000", maxColor: "#00ff00"},
        {type: "dataBar", color: "#0000ff"},
      ] as const), format: {bold: true}}}),
    worksheetDV: () => ({kind: "dataValidation.create", sheetId: sheetId(), definition: {ranges: [ruleCoverage()],
      condition: {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "literal", value: 0}},
      allowBlank: true, invalidBehavior: "warn"}}),
    "paste-special": () => {
      const captureSource = {sheetId: sheetId(), coord: cell()}, targetSheetId = sheetId(), at = cell();
      return {kind: "range.pasteSpecial", captureSource, sources: [], targetSheetId, targetRange: {start: at, end: at},
        options: {mode: "formats", operation: "none", skipBlanks: false, transpose: false}};
    },
    wholeAxisCopy: () => {
      const axis = pick(["rows", "columns", "sheet"] as const);
      const index = int(axis === "rows" ? hotRows : hotCols);
      return {kind: "range.copy", captureAxis: true, sourceSheetId: sheetId(), sourceRange: {
        start: {row: axis === "rows" ? index : 0, col: axis === "columns" ? index : 0},
        end: {row: axis === "rows" ? index : WHOLE_AXIS_END.row, col: axis === "columns" ? index : WHOLE_AXIS_END.col}},
        targetSheetId: sheetId(), targetStart: {row: axis === "rows" ? int(hotRows) : 0, col: axis === "columns" ? int(hotCols) : 0}};
    },
    wholeAxisMove: () => {
      const axis = pick(["rows", "columns", "sheet"] as const);
      const index = int(axis === "rows" ? hotRows : hotCols);
      return {kind: "range.move", sourceSheetId: sheetId(), sourceRange: {
        start: {row: axis === "rows" ? index : 0, col: axis === "columns" ? index : 0},
        end: {row: axis === "rows" ? index : WHOLE_AXIS_END.row, col: axis === "columns" ? index : WHOLE_AXIS_END.col}},
        targetSheetId: sheetId(), targetStart: {row: axis === "rows" ? int(hotRows) : 0, col: axis === "columns" ? int(hotCols) : 0}};
    },
    filter: () => {
      const id = sheetId();
      if (random() < 0.25) return {kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 1 + int(13), hidden: false}]};
      const operation = random();
      return operation < 0.15 ? {kind: "filter.reapply", target: {kind: "range", sheetId: id}} : operation < 0.3 ? {kind: "filter.remove", target: {kind: "range", sheetId: id}} : {
        kind: "filter.set", target: {kind: "range", sheetId: id},
        range: {start: {row: 0, col: 0}, end: {row: 13, col: 5}}, hasHeaders: true,
        criteria: {0: {type: "oneOf", values: ["alpha", 5, true]}},
      };
    },
    copy: () => {const r = range(), sid = sheetId(); return {kind: "range.copy", sourceSheetId: sid, sourceRange: r, targetSheetId: sid, targetStart: cell()};},
    fill: () => ({kind: "range.fill", sheetId: sheetId(), range: range(), options: {kind: "copy", direction: pick(["down", "right"] as const)}}),
    autofill: () => ({kind: "range.autofill", sheetId: sheetId(), source: range(), target: cell()}),
    format: () => ({kind: "cells.format", sheetId: sheetId(), writes: [{...cell(), format: pick([{bold: true}, {bold: null}, {bgColor: null}] as const)}]}),
    wholeAxisFormat: () => {
      const axis = pick(["row", "column", "sheet"] as const), index = int(axis === "row" ? hotRows : hotCols);
      return {kind: "cells.formatRanges", sheetId: sheetId(), ranges: [{
        start: {row: axis === "row" ? index : 0, col: axis === "column" ? index : 0},
        end: {row: axis === "row" ? index : WHOLE_AXIS_END.row, col: axis === "column" ? index : WHOLE_AXIS_END.col},
      }], format: pick([{bold: true}, {italic: true}, {bgColor: "#ffff00"}, {bold: null}, {bgColor: null}, {displayFormat: "0.00"}] as const)};
    },
    wholeAxisClear: () => {
      const axis = pick(["row", "column", "sheet"] as const), index = int(axis === "row" ? hotRows : hotCols);
      return {kind: pick(["cells.clearFormatting", "cells.clearAll"] as const), sheetId: sheetId(), ranges: [{
        start: {row: axis === "row" ? index : 0, col: axis === "column" ? index : 0},
        end: {row: axis === "row" ? index : WHOLE_AXIS_END.row, col: axis === "column" ? index : WHOLE_AXIS_END.col},
      }]};
    },
    clearFormat: () => ({kind: "cells.clearFormatting", sheetId: sheetId(), ranges: [range()]}),
    write: () => random() < 0.15 ? write(String(int(20)), "text") : write(literal()),
    formula: () => write(pick([
      () => `=SUM(${rangeText()})`, () => `=IF(${ref()}>3,${ref()},"x")`, () => `=${ref()}+${ref()}*2`, () => `=${ref()}&"-"&${ref()}`,
      () => `=COUNT(${rangeText()})+1`, () => `=MAX(${rangeText()})-MIN(${rangeText()})`, () => `=IFERROR(${ref()}/${ref()},0)`,
      () => `=AVERAGE(${rangeText()})`,
    ])()),
    spill: () => write(pick([
      () => `=SEQUENCE(${1 + int(4)},${1 + int(3)})`, () => `=TRANSPOSE(${rangeText()})`, () => `=SORT(${rangeText()})`,
      () => `=UNIQUE(${rangeText()})`, () => `=${rangeText()}*2`, () => `=FILTER(${rangeText()},${rangeText()}>3,"none")`,
    ])()),
    structure: () => ({kind: "sheet.spliceAxis", sheetId: sheetId(), axis: pick(["row", "column"] as const),
      operation: pick(["insert", "delete"] as const), index: int(hotRows), count: 1 + int(2)}),
    move: () => { const r = range(), sid = sheetId(); return {kind: "range.move", sourceSheetId: sid, sourceRange: r,
      targetSheetId: random() < 0.3 ? sheetId() : sid, targetStart: cell()}; },
    sort: () => { const r = range(); return {kind: "range.sort", sheetId: sheetId(), range: r, hasHeaders: random() < 0.3,
      keys: [{kind: "value", col: r.start.col + int(r.end.col - r.start.col + 1), order: pick(["asc", "desc"] as const)}]}; },
  };
  const active = families.filter(family => family !== "history");
  const steps: HarnessStep[] = [];
  for (let i = 0; i < config.length; i++) {
    if (families.includes("history") && random() < 0.2) steps.push({kind: random() < 0.6 ? "@undo" : "@redo"});
    else steps.push(GENERATORS[pick(active) as Exclude<HarnessFamily, "history">]());
  }
  return steps;
}

/** Seeded filtered-region regressions: geometry and compaction must remain
 * native-decodable at each intermediate version, including rejected commands. */
export function generateFilteredSteps(seed: number, scenario: "shift" | "paste" | "rangeDuplicates" | "tableDuplicates"): HarnessStep[] {
  const random = mulberry32(seed), top = 3 + Math.floor(random() * 3), sheetId = "sheet-1";
  const range = {start: {row: top, col: 0}, end: {row: top + 5, col: 1}};
  const duplicate = scenario === "rangeDuplicates" || scenario === "tableDuplicates";
  const matrix = duplicate ? [["K", "T"], ["a", "x"], ["a", "x"], ["b", "x"], ["c", "y"], ["c", "y"]] :
    [["K", "T"], ["a", "x"], ["b", "y"], ["c", "x"], ["d", "x"], ["e", "y"]];
  const steps: HarnessStep[] = [{kind: "cells.write", sheetId,
    writes: matrix.flatMap((values, offset) => values.map((input, col) => ({row: top + offset, col, input})))}];
  if (scenario === "tableDuplicates") steps.push({kind: "table.create", sheetId, ...range});
  steps.push({kind: "filter.set", target: scenario === "tableDuplicates" ? {kind: "table", sheetId, tableId: "table-1"} : {kind: "range", sheetId},
    ...(scenario === "tableDuplicates" ? {} : {range, hasHeaders: true}), criteria: {1: {type: "equals", value: "x"}}});
  if (scenario === "shift") steps.push(
    {kind: "range.shiftCells", sheetId, range: {start: {row: 1, col: 0}, end: {row: 1, col: 1}}, axis: "row", operation: "delete"},
    {kind: "range.shiftCells", sheetId, range: {start: {row: top + 1, col: 0}, end: {row: top + 1, col: 1}}, axis: "row", operation: "insert"},
    {kind: "range.shiftCells", sheetId, range: {start: {row: top - 1, col: 0}, end: {row: top + 5, col: 0}}, axis: "column", operation: "insert"},
    {kind: "range.shiftCells", sheetId, range: {start: {row: top - 1, col: 2}, end: {row: top + 5, col: 2}}, axis: "column", operation: "delete"},
  );
  else if (scenario === "paste") steps.push({kind: "range.copy", captureAxis: true, sourceSheetId: sheetId,
    sourceRange: {start: {row: top + 2, col: 0}, end: {row: top + 2, col: 1}}, targetSheetId: sheetId,
    targetStart: {row: top + 1, col: 0}, targetPlacement: {kind: "insertCells", shift: "down"}});
  else steps.push(scenario === "tableDuplicates" ? {kind: "table.removeDuplicates", tableId: "table-1", columnIndexes: [0, 1]} :
    {kind: "range.removeDuplicates", sheetId, range, hasHeaders: true, columnIndexes: [0, 1]});
  steps.push({kind: "@undo"}, {kind: "@redo"});
  return steps;
}

/** Environment access without Node typings (the package type-checks against DOM libs only). */
export const harnessEnv: Readonly<Record<string, string | undefined>> =
  (globalThis as {process?: {env: Record<string, string | undefined>}}).process?.env ?? {};

function equalJson(left: unknown, right: unknown): boolean {
  if (left === right) return true;
  if (typeof left !== "object" || typeof right !== "object" || !left || !right || Array.isArray(left) !== Array.isArray(right)) return false;
  const leftKeys = Object.keys(left), rightKeys = Object.keys(right);
  return leftKeys.length === rightKeys.length && leftKeys.every(key => Object.hasOwn(right, key)
    && equalJson((left as Record<string, unknown>)[key], (right as Record<string, unknown>)[key]));
}

const json = <T>(value: T): T => JSON.parse(JSON.stringify(value));

/** First differing path between two JSON values, for readable failure text. */
export function firstDifference(left: unknown, right: unknown, path = "$"): string | null {
  if (equalJson(left, right)) return null;
  if (typeof left === "object" && typeof right === "object" && left && right && Array.isArray(left) === Array.isArray(right)) {
    const keys = new Set([...Object.keys(left), ...Object.keys(right)]);
    for (const key of [...keys].sort()) {
      const diff = firstDifference((left as Record<string, unknown>)[key], (right as Record<string, unknown>)[key], `${path}.${key}`);
      if (diff) return diff;
    }
  }
  return `${path}: expected=${JSON.stringify(left)?.slice(0, 200)} actual=${JSON.stringify(right)?.slice(0, 200)}`;
}

function strictRoundTrip(runtime: WorkbookRuntime, config: HarnessConfig, stats?: HarnessStats): string | null {
  const live = json(runtime.snapshot().document());
  for (const sheet of Object.values(live.sheets)) for (const filter of Object.values(sheet.filters ?? {})) {
    for (const row of Object.keys(filter.hiddenRows).map(Number))
      if (!Number.isSafeInteger(row) || row < filter.range.start.row + Number(filter.hasHeaders)
        || row > filter.range.end.row - Number(filter.hasTotals) || Object.keys(filter.criteria).length === 0)
        return "Filter snapshot violates body invariant";
  }
  for (const table of Object.values(live.tables)) {
    for (const row of Object.keys(table.filter?.hiddenRows ?? {}).map(Number))
      if (!table.hasHeaders || !Number.isSafeInteger(row) || row < table.range.start.row + 1
        || row > table.range.end.row - Number(!!table.showTotals) || Object.keys(table.filter!.criteria).length === 0)
        return "Table filter snapshot violates body invariant";
  }
  let outcome;
  try {
    outcome = loadWorkbookRuntime(json(live), {formulaFunctionPacks: fullPreset, ...(config.calculationLimits ? {calculationLimits: config.calculationLimits} : {})}, () => {});
  } catch (error) {
    return `load threw: ${String(error)}`;
  }
  if (outcome.status !== "loaded") return `load rejected the exported document: ${JSON.stringify(outcome).slice(0, 300)}`;
  try {
    if (stats && outcome.report.resourceErrors > 0) stats.committedWithResourceError++;
    for (const object of Object.values(runtime.snapshot().document().sheetObjects)) {
      if (object.kind !== "chart") continue;
      const chartDiff = firstDifference(json(runtime.snapshot().chartData(object.id)), json(outcome.runtime.snapshot().chartData(object.id)));
      if (chartDiff) return `reloaded chart data differs: ${chartDiff}`;
      const definitionsDiff = firstDifference(json(runtime.snapshot().chartSeriesDefinitions(object.id)), json(outcome.runtime.snapshot().chartSeriesDefinitions(object.id)));
      if (definitionsDiff) return `reloaded chart definitions differ: ${definitionsDiff}`;
    }
    const diff = firstDifference(live, json(outcome.runtime.snapshot().document()));
    return diff ? `reloaded document differs from live (incremental vs rebuild): ${diff}` : null;
  } finally { outcome.runtime.dispose(); }
}

/** Run one step list. Returns the first failure, or null when everything agrees. */
export async function runSequence(steps: readonly HarnessStep[], config: HarnessConfig, rejections?: string[], stats?: HarnessStats): Promise<HarnessFailure | null> {
  let runtime = createWorkbookRuntime({rows: config.rows, cols: config.cols, formulaFunctionPacks: fullPreset,
    ...(config.calculationLimits ? {calculationLimits: config.calculationLimits} : {})}, () => {});
  try {
    for (let index = 1; index < config.sheets; index++) {
      const outcome = await runtime.execute({kind: "sheet.create", name: SHEET_NAMES[index]});
      if (outcome.status !== "committed") return {stepIndex: -1, step: {kind: "@undo"}, reason: `setup failed: ${JSON.stringify(outcome)}`};
    }
    if (config.authoredAxes) {
      const document = json(runtime.snapshot().document());
      const loaded = loadWorkbookRuntime({...document, sheets: Object.fromEntries(Object.entries(document.sheets).map(([id, sheet]) => [id, {...sheet,
        columnFormats: [{start: 2, end: 2, format: {bgColor: "#00ff00"}}],
        rowFormats: [{start: 6, end: 6, format: {}}, {start: 9, end: 9, format: {bgColor: "#0000ff"}},
          {start: sheet.gridRows + 3, end: sheet.gridRows + 3, format: {bgColor: "#ff00ff"}}],
      }]))}, {formulaFunctionPacks: fullPreset}, () => {});
      if (loaded.status !== "loaded") throw Error(loaded.message);
      runtime.dispose(); runtime = loaded.runtime;
    }
    // documents[d] is the exact version after d applied (not undone) commits.
    const stack: WorkbookHistoryChange[] = [], redo: WorkbookHistoryChange[] = [];
    const documents: unknown[] = [json(runtime.snapshot().document())];
    for (let stepIndex = 0; stepIndex < steps.length; stepIndex++) {
      const step = steps[stepIndex];
      const fail = (reason: string): HarnessFailure => ({stepIndex, step, reason});
      let committed = false;
      if (step.kind === "@undo" || step.kind === "@redo") {
        const source = step.kind === "@undo" ? stack : redo, change = source.pop();
        if (!change) {
          const reason = strictRoundTrip(runtime, config, stats);
          if (reason) return fail(reason);
          continue;
        }
        const outcome = await runtime.restore(change, step.kind === "@undo" ? "undo" : "redo");
        if (outcome.status !== "committed") return fail(`${step.kind} was not committed: ${JSON.stringify(outcome).slice(0, 300)}`);
        (step.kind === "@undo" ? redo : stack).push(change);
        const depth = stack.length, actual = json(runtime.snapshot().document());
        const diff = firstDifference(documents[depth], actual);
        if (diff) return fail(`${step.kind} did not restore the exact recorded version ${depth}: ${diff}`);
        committed = true;
      } else {
        // Capture at this step's version, so shrinking and replaying a seed uses
        // the same public clipboard path as a user copying then pasting formats.
        const beforeCapture = runtime.snapshot();
        let command: WorkbookCommand;
        try {command = step.kind === "range.copy" && step.captureAxis ? {
          kind: "range.paste", source: runtime.snapshot().captureRange(step.sourceSheetId, step.sourceRange),
          targetSheetId: step.targetSheetId, targetStart: step.targetStart,
          ...(step.targetPlacement ? {targetPlacement: step.targetPlacement} : {}),
        } : step.kind === "range.pasteSpecial" && step.captureSource ? (() => {
          const {captureSource, ...command} = step, sheet = runtime.snapshot().document().sheets[captureSource.sheetId];
          const at = {row: Math.min(captureSource.coord.row, sheet.gridRows - 1), col: Math.min(captureSource.coord.col, sheet.gridCols - 1)};
          return {...command, sources: [runtime.snapshot().captureRange(captureSource.sheetId, {start: at, end: at})]};
        })() : step;
        } catch (error) {
          if (!config.calculationLimits || !(error instanceof CalculationLimitError)) throw error;
          if (runtime.snapshot() !== beforeCapture) return fail("A rejected bounded clipboard read changed the snapshot");
          rejections?.push(`${stepIndex}:calculationLimit`);
          const reason = strictRoundTrip(runtime, config, stats);
          if (reason) return fail(reason);
          continue;
        }
        const beforeCommand = runtime.snapshot();
        const outcome = await runtime.execute(command);
        if (command.kind === "filter.reapply") {
          if (outcome.status === "rejected") {
            if (runtime.snapshot() !== beforeCommand) return fail("Rejected Reapply changed the published snapshot");
          } else {
            const after = runtime.snapshot().document(), before = beforeCommand.document(), target = command.target;
            const previousOwner = target.kind === "range" ? before.sheets[target.sheetId].filters![target.filterId ?? "default"] : before.tables[target.tableId];
            const previousFilter = target.kind === "range" ? before.sheets[target.sheetId].filters![target.filterId ?? "default"] : before.tables[target.tableId].filter!;
            const nextFilter = target.kind === "range" ? after.sheets[target.sheetId].filters![target.filterId ?? "default"] : after.tables[target.tableId].filter!;
            if (config.expectedReapplyHiddenRows && firstDifference(nextFilter.hiddenRows, config.expectedReapplyHiddenRows))
              return fail("Reapply snapshot differs from the literal fixture oracle");
            const {hiddenRows: _previousRows, ...definition} = previousFilter;
            const {hiddenRows: _nextRows, ...nextDefinition} = nextFilter;
            if (firstDifference(definition, nextDefinition)) return fail("Reapply changed the filter definition");
            const body = filterBody(previousOwner);
            if (Object.entries(after.sheets[target.sheetId].hiddenRows ?? {}).some(([row, hidden]) => hidden && Number(row) >= body.top && Number(row) <= body.bottom))
              return fail("Reapply retained manual body hides");
          }
        }
        if (outcome.status === "rejected" && ["invalidRangeCopy", "invalidRangeFill"].includes(outcome.code)
          && !["Range copy destination must contain the complete overwritten spill footprint.", "Fill destination must contain the complete overwritten spill footprint."].includes(outcome.message))
          return fail(`Unexpected transfer rejection: ${JSON.stringify(outcome)}`);
        if (outcome.status !== "committed") rejections?.push(`${stepIndex}:${outcome.status === "rejected" ? outcome.code : outcome.status}`);
        if (outcome.status !== "rejected" && command.kind === "sheet.setAxisVisibility" && command.axis === "row") {
          const after = runtime.snapshot().document(), sheet = after.sheets[command.sheetId];
          for (const [row, hidden] of new Map(command.writes.map(write => [write.index, write.hidden]))) {
            if (hidden) continue;
            if (sheet.hiddenRows?.[row] || Object.values(sheet.filters ?? {}).some(filter => filter.hiddenRows[row])
              || Object.values(after.tables).some(table => table.sheetId === sheet.id && table.filter?.hiddenRows[row]))
              return fail("Manual unhide retained an owner flag");
          }
        }
        if (outcome.status === "committed") {
          stack.push(outcome.commit.history); redo.length = 0;
          documents.length = stack.length; documents.push(json(runtime.snapshot().document()));
          committed = true;
        }
      }
      if (committed) {
        if (["range.copy", "range.paste", "range.move", "range.fill", "range.autofill", "range.pasteSpecial", "range.sort"].includes(step.kind)) {
          for (const sheet of Object.values(runtime.snapshot().document().sheets)) for (const {row, col, data} of sheet.cells) {
            if (data.format === undefined || Object.keys(data.format).length) continue;
            if (!sheet.rowFormats?.some(run => row >= run.start && row <= run.end) && !sheet.columnFormats?.some(run => col >= run.start && col <= run.end))
              return fail(`Explicit default outside axis coverage: ${sheet.id}!${row}:${col}`);
          }
        }
        if (stats && Object.values(runtime.snapshot().document().sheets).some(sheet => sheet.cells.some(cell => cell.data.format !== undefined && Object.keys(cell.data.format).length === 0))) {
          stats.committedWithExplicitDefault = (stats.committedWithExplicitDefault ?? 0) + 1;
        }
      }
      const reason = strictRoundTrip(runtime, config, stats);
      if (reason) return fail(reason);
    }
    const final = json(runtime.snapshot().document());
    const depthAtEnd = stack.length;
    // Rewind everything, then replay everything: ends must equal the recorded versions.
    const undone: WorkbookHistoryChange[] = [];
    while (stack.length) {
      const change = stack.pop()!, outcome = await runtime.restore(change, "undo");
      if (outcome.status !== "committed") return {stepIndex: steps.length, step: "final-undo", reason: `undo to depth ${stack.length} rejected: ${JSON.stringify(outcome).slice(0, 300)}`};
      const reason = strictRoundTrip(runtime, config, stats);
      if (reason) return {stepIndex: steps.length, step: "final-undo", reason};
      undone.push(change);
    }
    const initialDiff = firstDifference(documents[0], json(runtime.snapshot().document()));
    if (initialDiff) return {stepIndex: steps.length, step: "final-undo", reason: `undo of all ${depthAtEnd} commits did not restore the initial version: ${initialDiff}`};
    while (undone.length) {
      const change = undone.pop()!, outcome = await runtime.restore(change, "redo");
      if (outcome.status !== "committed") return {stepIndex: steps.length, step: "final-redo", reason: `redo rejected: ${JSON.stringify(outcome).slice(0, 300)}`};
      const reason = strictRoundTrip(runtime, config, stats);
      if (reason) return {stepIndex: steps.length, step: "final-redo", reason};
    }
    const finalDiff = firstDifference(final, json(runtime.snapshot().document()));
    if (finalDiff) return {stepIndex: steps.length, step: "final-redo", reason: `redo of all ${depthAtEnd} commits did not restore the final version: ${finalDiff}`};
    return null;
  } finally { runtime.dispose(); }
}

/** Delta-debugging (ddmin) over the step list, preserving "still fails". */
export async function shrink(steps: readonly HarnessStep[], config: HarnessConfig, budget = 400): Promise<HarnessStep[]> {
  let current = [...steps], granularity = 2, runs = 0;
  while (current.length >= 2 && runs < budget) {
    const size = Math.ceil(current.length / granularity);
    let reduced = false;
    for (let start = 0; start < current.length && runs < budget; start += size) {
      const candidate = [...current.slice(0, start), ...current.slice(start + size)];
      if (!candidate.length) continue;
      runs++;
      if (await runSequence(candidate, config)) { current = candidate; granularity = Math.max(granularity - 1, 2); reduced = true; break; }
    }
    if (!reduced) { if (granularity >= current.length) break; granularity = Math.min(current.length, granularity * 2); }
  }
  return current;
}

/** Random transfers may partially overwrite spills; runSequence checks their
 * precise guard messages before accepting these two additional codes. */
export const EXPECTED_REJECTION_CODES: readonly string[] = ["unchanged", "invalidStructuralEdit", "invalidRangeMove", "invalidSort", "invalidRangeCopy", "invalidRangeFill", "invalidFilter", "invalidFilterTarget", "noActiveFilterCriteria"];

/** The low-limit variant: ranges of the hot area exceed these per-formula limits, so formulas show #CALC!. */
export const LOW_CALCULATION_LIMITS: Partial<CalculationLimits> = {maxCellReads: 40, maxExpressionSteps: 150, maxArrayCells: 12};
/** Under low limits a move or sort over many cells also exhausts the command's own cumulative budget: that
 * non-formula work is still refused (calculationLimit), and is the only added expected rejection. */
export const LOW_LIMIT_EXPECTED_REJECTION_CODES: readonly string[] = [...EXPECTED_REJECTION_CODES, "calculationLimit"];

/** Rejection codes ("<step>:<code>") the commands of a seed produced; a rejected command is skipped by the run. */
export async function rejectionsOf(seed: number, families: readonly HarnessFamily[] = FAMILIES): Promise<string[]> {
  const config = configFor(seed), rejections: string[] = [];
  await runSequence(generateSteps(seed, config, families), config, rejections);
  return rejections;
}

/** Runs a seed; on failure returns a reproducible report (seed, step, minimized commands). With `variant`, the run
 * uses its calculation limits and rejection codes, and records into `stats`. */
export async function checkSeed(seed: number, families: readonly HarnessFamily[] = FAMILIES,
  variant?: {readonly calculationLimits: Partial<CalculationLimits>; readonly expectedRejections: readonly string[]; readonly stats?: HarnessStats}): Promise<string | null> {
  const config: HarnessConfig = {...configFor(seed), ...(variant ? {calculationLimits: variant.calculationLimits} : {})};
  const steps = generateSteps(seed, config, families);
  const rejections: string[] = [];
  const failure = await runSequence(steps, config, rejections, variant?.stats);
  const expected = variant?.expectedRejections ?? EXPECTED_REJECTION_CODES;
  const unexpected = rejections.filter(entry => !expected.includes(entry.slice(entry.indexOf(":") + 1)));
  if (!failure && unexpected.length) return `differential harness: seed=${seed} had unexpected command rejections (step:code): ${unexpected.join(", ")}`;
  if (!failure) return null;
  const minimal = await shrink(steps, config);
  const again = await runSequence(minimal, config);
  return [`differential harness failure: seed=${seed} step=${failure.stepIndex} of ${steps.length}`,
    `reason: ${failure.reason}`, `failing step: ${JSON.stringify(failure.step)}`,
    `config: ${JSON.stringify(config)}`,
    `replay: HARNESS_SEED=${seed} npm --workspace @msheet/workbook-runtime run test:harness`,
    `minimized (${minimal.length} steps${again ? `, step ${again.stepIndex}: ${again.reason}` : ", no longer fails?"}):`,
    ...minimal.map((step, i) => `  ${i}: ${JSON.stringify(step)}`)].join("\n");
}
