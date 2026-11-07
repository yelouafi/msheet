import type {ColorSpec} from "@msheet/core/colors";
import {buildAxisFormatRuns, findAxisFormat} from "@msheet/core/axis-formats";
import type {AxisFormatRun, Worksheet} from "@msheet/core/types";
import type {XlsxCoreColumnDimensionRecord, XlsxCoreStyleRecord, XlsxCoreWorksheetRecord} from "@msheet/xlsx";
import {AUTOMATIC_FONT_IMPORT_WARNING, INHERITED_FONT_EXPORT_WARNING, materializeInheritedFontColor, cellToCoreStyle, coreStyleToCellFormat, CoreStyleRegistry} from "./xlsx-codec-cells-styles";
import {WarningBag} from "./xlsx-codec-shared";

// Internal deterministic work oracle; not exported from the package API.
export const axisImportWork = {dimensionVisits: 0, outlineVisits: 0};

/** Clip at boundaries using source order as priority. Each source contributes
 * two events; a max heap selects the later record in O(k log k). */
function clipColumns(segments: {start: number; end: number; format: AxisFormatRun["format"] | undefined}[], warnings: WarningBag, sheetName: string): AxisFormatRun[] {
  const events = segments.flatMap((run, source) => [{index: run.start, source, start: true}, {index: run.end + 1, source, start: false}])
    .sort((a, b) => a.index - b.index || Number(a.start) - Number(b.start));
  const active = new Set<number>(), heap: number[] = [], clipped: AxisFormatRun[] = [];
  // Prefix maximum of earlier source ends detects overlap once per later
  // record, even when it bridges several disjoint earlier records.
  const starts = [...new Set(segments.map(run => run.start))].sort((a, b) => a - b);
  const prefixEnds = new Array<number>(starts.length + 1).fill(-1);
  let overlaps = 0;
  for (const run of segments) {
    let low = 0, high = starts.length;
    while (low < high) {
      const middle = (low + high) >> 1;
      if (starts[middle] <= run.end) low = middle + 1; else high = middle;
    }
    let previousEnd = -1;
    for (let index = low; index > 0; index -= index & -index) previousEnd = Math.max(previousEnd, prefixEnds[index]);
    if (previousEnd >= run.start) overlaps++;
    low = 0; high = starts.length;
    while (low < high) {
      const middle = (low + high) >> 1;
      if (starts[middle] < run.start) low = middle + 1; else high = middle;
    }
    for (let index = low + 1; index < prefixEnds.length; index += index & -index) prefixEnds[index] = Math.max(prefixEnds[index], run.end);
  }
  function push(value: number) {
    let index = heap.length; heap.push(value);
    while (index > 0) {
      const parent = (index - 1) >> 1;
      if (heap[parent] >= value) break;
      heap[index] = heap[parent]; index = parent;
    }
    heap[index] = value;
  }
  function pop() {
    const last = heap.pop()!;
    if (!heap.length) return;
    let index = 0;
    while (index * 2 + 1 < heap.length) {
      let child = index * 2 + 1;
      if (child + 1 < heap.length && heap[child + 1] > heap[child]) child++;
      if (heap[child] <= last) break;
      heap[index] = heap[child]; index = child;
    }
    heap[index] = last;
  }
  for (let cursor = 0; cursor < events.length;) {
    const index = events[cursor].index;
    while (cursor < events.length && events[cursor].index === index) {
      const event = events[cursor++];
      if (event.start) {active.add(event.source); push(event.source);}
      else active.delete(event.source);
    }
    while (heap.length && !active.has(heap[0])) pop();
    const format = heap.length ? segments[heap[0]].format : undefined;
    if (format && cursor < events.length) clipped.push({start: index, end: events[cursor].index - 1, format});
  }
  if (overlaps) warnings.add("unsupported-cell-style", `Axis formats: ${overlaps} overlapping column records; later records win.`, sheetName);
  return clipped;
}

/** Diagnostics count source XML records, never the coordinates they cover. */
export function importAxisFormats(source: XlsxCoreWorksheetRecord, styles: readonly XlsxCoreStyleRecord[], warnings: WarningBag, automaticFontStyles: ReadonlySet<number>) {
  let borders = 0, centerContinuous = 0, automaticFonts = 0;
  function format(styleIndex: number | undefined) {
    if (styleIndex === undefined) return undefined;
    const style = styles[styleIndex] ?? {};
    if (style.border && Object.keys(style.border).length) borders++;
    let mapped = coreStyleToCellFormat(style);
    if (automaticFontStyles.has(styleIndex)) {
      automaticFonts++;
      mapped = {...mapped, textColor: "#000000"};
    }
    if (style.alignment?.horizontal === "centerContinuous") {
      centerContinuous++;
      if (mapped) delete mapped.align;
    }
    return mapped && Object.keys(mapped).length ? mapped : undefined;
  }
  let mappedDefaultRows = 0;
  const rowFormats = buildAxisFormatRuns(source.rows.flatMap(row => {
    const mapped = format(row.styleIndex);
    if (row.styleIndex !== undefined && mapped === undefined) mappedDefaultRows++;
    return mapped ? [{start: row.index, end: row.index, format: mapped}] : [];
  }).sort((a, b) => a.start - b.start));
  const columnSegments = source.columns.flatMap(column => {
    const mapped = format(column.styleIndex);
    return column.styleIndex !== undefined ? [{start: column.min, end: column.max, format: mapped}] : [];
  });
  const columnFormats = buildAxisFormatRuns(clipColumns(columnSegments, warnings, source.name));
  if (borders) warnings.add("unsupported-cell-style", `Axis formats: ${borders} source record(s) have borders; axis borders were dropped.`, source.name);
  if (centerContinuous) warnings.add("unsupported-cell-style", `Axis formats: ${centerContinuous} source record(s) use centerContinuous; horizontal alignment was dropped.`, source.name);
  if (automaticFonts) warnings.add("unsupported-cell-style", `Axis formats: ${automaticFonts} source record(s): ${AUTOMATIC_FONT_IMPORT_WARNING}`, source.name);
  let defaults = 0;
  for (const cell of source.cells) {
    if (coreStyleToCellFormat(styles[cell.styleIndex ?? 0] ?? {}) === undefined && cell.value !== undefined
      && (findAxisFormat(rowFormats, cell.row) || findAxisFormat(columnFormats, cell.col))) defaults++;
  }
  if (defaults) warnings.add("unsupported-cell-style", `Axis formats: ${defaults} explicit-default value cell(s) inside styled axes inherit the axis format in msheet; Excel displays the default format. Explicit-default markers are deferred to RC-S2.`, source.name);
  const defaultRows = columnFormats?.length ? mappedDefaultRows : 0;
  if (defaultRows) warnings.add("unsupported-cell-style", `Axis formats: ${defaultRows} explicit-default row record(s) crossing styled columns inherit the column format in msheet; explicit-default markers are deferred to RC-S2.`, source.name);
  return {...(rowFormats ? {rowFormats} : {}), ...(columnFormats ? {columnFormats} : {})};
}

/** Reuse the cell-XF mapping's visible loss categories, counted per output axis
 * record. The standalone reader intentionally retains no extra source fields. */
export function axisStyleIndex(run: NonNullable<Worksheet["columnFormats"]>[number], registry: CoreStyleRegistry,
  losses: Map<string, number>, count = 1, defaultTextColor?: ColorSpec): number {
  const warnings = new WarningBag();
  const format = materializeInheritedFontColor(run.format, defaultTextColor);
  if (format !== run.format) warnings.add("unsupported-cell-style", INHERITED_FONT_EXPORT_WARNING);
  const style = cellToCoreStyle({input: "", value: null, format}, undefined, warnings, "");
  for (const warning of warnings.values()) {
    const key = JSON.stringify([warning.code, warning.message]);
    losses.set(key, (losses.get(key) ?? 0) + count);
  }
  // A default-valued whole-axis format still masks the other axis. Explicit
  // zero indent is a representable default XF that retains that coverage.
  return registry.add(coreStyleToCellFormat(style) ? style : {...style, alignment: {...style.alignment, indent: 0}});
}

export function publishAxisExportLosses(losses: Map<string, number>, warnings: WarningBag, sheetName: string): void {
  for (const [key, count] of losses) {
    const [code, message] = JSON.parse(key);
    warnings.add(code, `Axis formats: ${count} source record(s): ${message}`, sheetName);
  }
}

/** Sweep boundaries, not column coordinates. Dimension entries are sparse;
 * each style run contributes only its start and end boundary. */
export function exportColumnFormats(sheet: Worksheet, dimensions: readonly XlsxCoreColumnDimensionRecord[], registry: CoreStyleRegistry,
  losses: Map<string, number>, defaultTextColor?: ColorSpec): XlsxCoreColumnDimensionRecord[] {
  const byIndex = new Map(dimensions.map(dimension => [dimension.min, dimension]));
  const boundaries = new Set<number>();
  for (const dimension of dimensions) {boundaries.add(dimension.min); boundaries.add(dimension.max + 1);}
  const styled = (sheet.columnFormats ?? []).map(run => {
    boundaries.add(run.start); boundaries.add(run.end + 1);
    // Keep categories until partitioning/coalescing establishes output records.
    const runLosses = new Map<string, number>();
    return {...run, styleIndex: axisStyleIndex(run, registry, runLosses, 1, defaultTextColor), losses: runLosses};
  });
  const indexes = [...boundaries].sort((a, b) => a - b);
  const columns: XlsxCoreColumnDimensionRecord[] = [];
  const columnLosses: Set<string>[] = [];
  let cursor = 0, previousKey = "";
  for (let i = 0; i + 1 < indexes.length; i++) {
    const min = indexes[i], max = indexes[i + 1] - 1;
    while (cursor < styled.length && styled[cursor].end < min) cursor++;
    const run = styled[cursor]?.start <= min ? styled[cursor] : undefined;
    const dimension = byIndex.get(min);
    const {min: _min, max: _max, ...fields} = dimension ?? {min, max};
    const attributes = {...fields, ...(run ? {styleIndex: run.styleIndex} : {})};
    if (!Object.keys(attributes).length) {previousKey = ""; continue;}
    const key = JSON.stringify(attributes), previous = columns[columns.length - 1];
    if (previous && previous.max + 1 === min && previousKey === key) {
      columns[columns.length - 1] = {...previous, max};
      for (const category of run?.losses.keys() ?? []) columnLosses[columnLosses.length - 1].add(category);
    } else {
      columns.push({min, max, ...attributes});
      columnLosses.push(new Set(run?.losses.keys()));
    }
    previousKey = key;
  }
  for (const categories of columnLosses) {
    for (const category of categories) losses.set(category, (losses.get(category) ?? 0) + 1);
  }
  return columns;
}
