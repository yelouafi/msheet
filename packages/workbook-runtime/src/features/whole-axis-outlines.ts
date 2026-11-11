import type {RectBounds} from "@msheet/core/bounds";
import type {WorksheetOutlineGroup} from "@msheet/core/types";
import type {Immutable} from "../internal/owned-data";
import type {AuthoredSheet} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import {decodeDocumentOutline} from "./document-outline";

/** Absolute, id-less laminar intervals. Clipping identical parent/child spans
 * merges them with collapsed OR; Excel's redundant clipped depth is not kept. */
type CapturedGroup = Readonly<Pick<WorksheetOutlineGroup, "start" | "end" | "collapsed">>;
export type CapturedAxisOutlines = {readonly rows?: readonly CapturedGroup[]; readonly columns?: readonly CapturedGroup[]};
type Axis = "rows" | "columns" | "sheet";
type OutlineHost = Immutable<Pick<AuthoredSheet, "rowGroups" | "columnGroups">>;
type OutlineSheet = Immutable<Pick<AuthoredSheet, "id" | "gridRows" | "gridCols" | "rowGroups" | "columnGroups">>;
type OutlineUpdate = {rowGroups?: readonly Immutable<WorksheetOutlineGroup>[]; columnGroups?: readonly Immutable<WorksheetOutlineGroup>[]};
type Interval = {start: number; end: number};
const intersects = (a: Interval, b: Interval) => a.start <= b.end && b.start <= a.end;
const order = (a: Interval, b: Interval) => a.start - b.start || b.end - a.end;

export function captureAxisOutlines(sheet: OutlineHost, axis: Axis | undefined,
  bounds: Immutable<RectBounds>, budget: CalculationBudget): CapturedAxisOutlines | undefined {
  if (!axis) return undefined;
  const capture = (groups: readonly CapturedGroup[] | undefined, first: number, last: number) => {
    const spans = new Map<string, {start: number; end: number; collapsed: boolean}>();
    for (const group of groups ?? []) {
      budget.charge("maxCellReads", 1);
      const start = Math.max(first, group.start), end = Math.min(last, group.end);
      if (start > end) continue;
      const key = `${start}:${end}`, previous = spans.get(key);
      if (previous) previous.collapsed ||= group.collapsed;
      else {budget.charge("maxMaterializedCells", 1); spans.set(key, {start, end, collapsed: group.collapsed});}
    }
    return [...spans.values()].sort((a, b) => {budget.charge("maxExpressionSteps", 1); return order(a, b);});
  };
  return {...(axis !== "columns" ? {rows: capture(sheet.rowGroups, bounds.topLeft.row, bounds.bottomRight.row)} : {}),
    ...(axis !== "rows" ? {columns: capture(sheet.columnGroups, bounds.topLeft.col, bounds.bottomRight.col)} : {})};
}

export class OutlineTransferIdentityError extends Error {}

/** One allocator per transfer, including both sheets of a cut. Occupancy is PRE
 * workbook-wide, even for groups removed by this transfer. */
export function createOutlineTransferAllocator(sheets: Readonly<Record<string, OutlineHost>>, initialNextObject: number, budget: CalculationBudget) {
  const occupied = new Set<string>();
  for (const sheetId in sheets) if (Object.hasOwn(sheets, sheetId)) {
    budget.charge("maxCellReads", 1);
    const sheet = sheets[sheetId];
    for (const groups of [sheet.rowGroups, sheet.columnGroups]) for (const group of groups ?? []) {
      budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1); occupied.add(group.id);
    }
  }
  let nextObject = initialNextObject;
  return {
    get nextObject() {return nextObject;},
    allocate() {
      if (!Number.isSafeInteger(nextObject) || nextObject < 1 || nextObject >= Number.MAX_SAFE_INTEGER)
        throw new OutlineTransferIdentityError("Outline identity allocation is exhausted.");
      const id = `outline-${nextObject}`;
      if (occupied.has(id)) throw new TypeError("Outline identity already exists.");
      budget.charge("maxMaterializedCells", 1); occupied.add(id); nextObject++; return id;
    },
  };
}
type Allocator = ReturnType<typeof createOutlineTransferAllocator>;

/** Segment sweep over PRE origins. No worksheet-sized hidden map or per-lane
 * materialization: boundaries come only from touched groups and transfer edges. */
function rebuild(current: readonly Immutable<WorksheetOutlineGroup>[] | undefined, captured: readonly CapturedGroup[],
  destination: Interval | undefined, vacated: Interval | undefined, offset: number, count: number,
  allocator: Allocator, budget: CalculationBudget) {
  const seeds = [destination, vacated].filter((span): span is Interval => span !== undefined);
  budget.charge("maxMaterializedCells", seeds.length);
  const windows: Interval[] = seeds.map(span => ({...span}));
  for (const group of current ?? []) {
    budget.charge("maxExpressionSteps", seeds.length);
    if (seeds.some(span => group.start <= span.end + 1 && group.end >= span.start - 1)) {
      budget.charge("maxMaterializedCells", 1); windows.push({start: group.start, end: group.end});
    }
  }
  windows.sort((a, b) => {budget.charge("maxExpressionSteps", 1); return order(a, b);});
  const components: Interval[] = [];
  for (const span of windows) {
    budget.charge("maxExpressionSteps", 1);
    const tail = components.at(-1);
    if (tail && span.start <= tail.end + 1) tail.end = Math.max(tail.end, span.end);
    else {budget.charge("maxMaterializedCells", 1); components.push({...span});}
  }
  const retained: Immutable<WorksheetOutlineGroup>[] = [], touched: Immutable<WorksheetOutlineGroup>[] = [];
  // There are at most two components (destination and vacated source).
  for (const group of current ?? []) {
    budget.charge("maxExpressionSteps", components.length); budget.charge("maxMaterializedCells", 1);
    (components.some(window => intersects(window, group)) ? touched : retained).push(group);
  }
  const existing = new Map<string, Immutable<WorksheetOutlineGroup>>();
  for (const group of touched) {budget.charge("maxMaterializedCells", 1); existing.set(`${group.start}:${group.end}`, group);}
  type Run = {start: number; end: number; collapsed: boolean; parent?: Run};
  const rebuilt: Run[] = [];
  for (const window of components) {
    type Event = {at: number; group: CapturedGroup; captured: boolean; add: boolean};
    const events: Event[] = [];
    const breaks = new Set<number>([window.start, window.end + 1]);
    const edge = (span: Interval | undefined) => {
      if (!span || !intersects(span, window)) return;
      breaks.add(Math.max(window.start, span.start)); breaks.add(Math.min(window.end + 1, span.end + 1));
    };
    edge(destination); edge(vacated);
    const include = (group: CapturedGroup, fromCapture: boolean) => {
      if (!intersects(group, window)) return;
      budget.charge("maxMaterializedCells", 4);
      events.push({at: group.start, group, captured: fromCapture, add: true}, {at: group.end + 1, group, captured: fromCapture, add: false});
      breaks.add(group.start); breaks.add(group.end + 1);
    };
    for (const group of touched) {budget.charge("maxExpressionSteps", 1); include(group, false);}
    if (destination) for (const group of captured) {
      budget.charge("maxExpressionSteps", 1);
      include({...group, start: group.start + offset, end: group.end + offset}, true);
    }
    events.sort((a, b) => {budget.charge("maxExpressionSteps", 1);
      return a.at - b.at || Number(a.add) - Number(b.add) || (a.add ? order(a.group, b.group) : -order(a.group, b.group));});
    const boundaries = [...breaks].sort((a, b) => {budget.charge("maxExpressionSteps", 1); return a - b;});
    const targetStack: CapturedGroup[] = [], captureStack: CapturedGroup[] = [];
    let cursor = 0, previous: readonly CapturedGroup[] = [], previousRuns: Run[] = [], previousDestination = false;
    for (let index = 0; index < boundaries.length - 1; index++) {
      const start = boundaries[index], end = boundaries[index + 1] - 1;
      while (cursor < events.length && events[cursor].at <= start) {
        budget.charge("maxExpressionSteps", 1);
        const event = events[cursor++], stack = event.captured ? captureStack : targetStack;
        if (event.add) stack.push(event.group); else stack.pop();
      }
      const isDestination = destination !== undefined && start >= destination.start && start <= destination.end;
      const isVacated = vacated !== undefined && start >= vacated.start && start <= vacated.end;
      const origin = isDestination ? captureStack : isVacated ? [] : targetStack;
      const runs: Run[] = [];
      for (let depth = 0; depth < origin.length; depth++) {
        budget.charge("maxExpressionSteps", 1); budget.charge("maxMaterializedCells", 1);
        const group = origin[depth], prior = previous[depth], priorRun = previousRuns[depth];
        const parent = runs[depth - 1];
        const joined = prior && priorRun && priorRun.end === start - 1 && priorRun.parent === parent
          && (group === prior || isDestination !== previousDestination && group.collapsed === prior.collapsed);
        if (joined) {priorRun.end = end; runs.push(priorRun);}
        else {const run = {start, end, collapsed: group.collapsed, ...(parent ? {parent} : {})}; runs.push(run); rebuilt.push(run);}
      }
      // Stacks mutate at the next edge; retain this segment's keys separately.
      budget.charge("maxMaterializedCells", origin.length);
      previous = [...origin]; previousRuns = runs; previousDestination = isDestination;
    }
  }
  // Parents precede children. Identical intervals reduce redundant depth, with
  // collapse OR preserving every origin lane's effective hidden state.
  const unique = new Map<string, Run>();
  for (const run of rebuilt) {
    budget.charge("maxExpressionSteps", 1);
    const key = `${run.start}:${run.end}`, parent = unique.get(key);
    if (parent) parent.collapsed ||= run.collapsed;
    else {budget.charge("maxMaterializedCells", 1); unique.set(key, run);}
  }
  const ordered = [...unique.values()].sort((a, b) => {budget.charge("maxExpressionSteps", 1); return order(a, b);});
  for (const run of ordered) {
    budget.charge("maxMaterializedCells", 1);
    const old = existing.get(`${run.start}:${run.end}`);
    retained.push(old && old.collapsed === run.collapsed ? old : {id: old?.id ?? allocator.allocate(), start: run.start, end: run.end, collapsed: run.collapsed});
  }
  retained.sort((a, b) => {budget.charge("maxExpressionSteps", 1); return order(a, b);});
  decodeDocumentOutline(retained, count, budget);
  return !retained.length && !current?.length ? current : retained;
}

/** Rebuild target first, then source on a cross-sheet cut. Same-sheet cuts use
 * one PRE sweep over the union, never an intermediate remove-and-paste state. */
export function prepareWholeAxisOutlines(target: OutlineSheet, captured: CapturedAxisOutlines | undefined,
  axis: Axis, bounds: Immutable<RectBounds>, start: {row: number; col: number}, grid: {rows: number; cols: number},
  allocator: Allocator, budget: CalculationBudget, cutSource?: OutlineSheet) {
  const targetGroups: OutlineUpdate = {};
  const sourceGroups: typeof targetGroups = {};
  for (const sourcePass of cutSource && cutSource.id !== target.id ? [false, true] : [false]) for (const vertical of [true, false]) {
    if (vertical ? axis === "columns" : axis === "rows") continue;
    const field = vertical ? "rowGroups" : "columnGroups", count = vertical ? grid.rows : grid.cols;
    const from = vertical ? bounds.topLeft.row : bounds.topLeft.col, through = vertical ? bounds.bottomRight.row : bounds.bottomRight.col;
    const to = vertical ? start.row : start.col;
    const destination = axis === "sheet" ? {start: 0, end: count - 1} : {start: to, end: to + through - from};
    const vacated = {start: from, end: Math.min(through, ((vertical ? cutSource?.gridRows : cutSource?.gridCols) ?? count) - 1)};
    const next = sourcePass
      ? rebuild(cutSource![field], [], undefined, vacated, 0, vertical ? cutSource!.gridRows : cutSource!.gridCols, allocator, budget)
      : rebuild(target[field], (vertical ? captured?.rows : captured?.columns) ?? [], destination,
        cutSource?.id === target.id ? vacated : undefined, to - from, count, allocator, budget);
    const current = (sourcePass ? cutSource! : target)[field];
    // An omitted update preserves absent/empty fields. Explicit undefined
    // removes a previously populated field when its last group disappears.
    if (next?.length || current?.length) (sourcePass ? sourceGroups : targetGroups)[field] = next?.length ? next : undefined;
  }
  return {targetGroups, sourceGroups};
}

/** Compose prepared outline fields into a private candidate, deleting cleared
 * fields rather than publishing empty collections or explicit undefined. */
export function applyWholeAxisOutlineUpdate<T extends OutlineHost>(sheet: T, update: OutlineUpdate): T {
  if (!Object.hasOwn(update, "rowGroups") && !Object.hasOwn(update, "columnGroups")) return sheet;
  const next = {...sheet, ...update};
  if (Object.hasOwn(update, "rowGroups") && update.rowGroups === undefined) delete next.rowGroups;
  if (Object.hasOwn(update, "columnGroups") && update.columnGroups === undefined) delete next.columnGroups;
  return next;
}
