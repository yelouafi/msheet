import {resolveCellTextRuns, type ResolvedCellTextRun} from "./resolve-cell-text-runs";
import type {FormattedCellDisplay} from "./cell-display";
import {presentCellFormat} from "@msheet/core/cell-format";
import {packCellKey, type CellKey} from "@msheet/core/cell-address";
import { deriveWorkbookCheckboxReadModel, type WorkbookCheckboxReadModel } from "./workbook-checkbox";
import { SpreadsheetError } from "@msheet/core/errors";
import { expandBoundsToMergedRegions, getMergeBounds } from "@msheet/core/merges";
import { doBoundsIntersect, isBoundsContained, isCoordInBounds, normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import { ownData } from "@msheet/core/owned-data";
import type { CellCoord } from "@msheet/core/types";
import type { WorkbookSnapshot, WorkbookCellSnapshot, WorkbookCellFormatSnapshot, WorkbookSheetDetails, WorkbookCellLayoutFact } from "@msheet/workbook-runtime";
import type { WorkbookSessionSnapshot } from "./workbook-session";
import {applySheetZeroDisplay} from "./sheet-zero-display";
import { formatCellDisplay, getCellDisplayAlignment, getCellDisplayTextColor } from "./cell-display";

/** Spreadsheet meaning for a captured cell; pixel placement stays in renderer. */
export function getWorkbookCellReadModel(snapshot: WorkbookSessionSnapshot, coord: Readonly<CellCoord>, sheetId = snapshot.activeSheetId) {
  const workbook = snapshot.workbook, sheet = workbook.sheet(sheetId);
  if (!Number.isSafeInteger(coord.row) || !Number.isSafeInteger(coord.col) || coord.row < 0 || coord.col < 0
    || coord.row >= sheet.rows || coord.col >= sheet.columns) throw new RangeError("Cell read is outside its worksheet.");
  const bounds = getMergeBounds(sheet, coord), anchor = bounds.topLeft;
  const stored = workbook.cell(sheetId, anchor), presentation = workbook.format(sheetId, anchor);
  return deriveWorkbookCellReadModel(snapshot, coord, sheetId, bounds, stored, presentation,
    workbook.pivotCellStyles(sheetId, {start: anchor, end: anchor})[0]?.pivotTableStyle,
    deriveWorkbookCheckboxReadModel(sheet.dataValidationRules ?? [], sheetId, anchor, stored));
}

function deriveWorkbookCellReadModel(snapshot: WorkbookSessionSnapshot, coord: Readonly<CellCoord>, sheetId: string,
  bounds: RectBounds, stored: WorkbookCellSnapshot | undefined, presentation: WorkbookCellFormatSnapshot, pivotTableStyle?: ReturnType<WorkbookSessionSnapshot["workbook"]["pivotCellStyles"]>[number]["pivotTableStyle"], checkbox?: WorkbookCheckboxReadModel | null) {
  return decorateWorkbookCellReadModel(snapshot, deriveWorkbookCellContentReadModel(snapshot.workbook, coord, sheetId, bounds, stored, presentation, pivotTableStyle, checkbox));
}

function deriveWorkbookCellContentReadModel(workbook: WorkbookSnapshot, coord: Readonly<CellCoord>, sheetId: string, bounds: RectBounds,
  stored: WorkbookCellSnapshot | undefined, presentation: WorkbookCellFormatSnapshot,
  pivotTableStyle?: ReturnType<WorkbookSessionSnapshot["workbook"]["pivotCellStyles"]>[number]["pivotTableStyle"], checkbox?: WorkbookCheckboxReadModel | null) {
  const anchor = bounds.topLeft;
  const {cell, display, textAlign, centerAcrossSelection, textColor, defaultTextColor} = deriveWorkbookCellText(workbook, sheetId, stored, presentation);
  const isAnchor = anchor.row === coord.row && anchor.col === coord.col;
  return ownData({sheetId, coord: {...coord}, anchor, bounds, cell, hasContent: stored !== undefined && stored.value !== null,
    ...(pivotTableStyle ? {pivotTableStyle} : {}), ...(checkbox ? {checkbox} : {}),
    hidden: presentation.hidden, display, textAlign, centerAcrossSelection, textColor, ...(defaultTextColor ? {defaultTextColor} : {}),
    isAnchor, isCovered: !isAnchor,
    isMerged: bounds.topLeft.row !== bounds.bottomRight.row || bounds.topLeft.col !== bounds.bottomRight.col});
}

function decorateWorkbookCellReadModel(snapshot: WorkbookSessionSnapshot, model: ReturnType<typeof deriveWorkbookCellContentReadModel>) {
  const {sheetId, anchor, bounds} = model;
  const {checkbox, ...content} = model;
  return ownData({...content, ...(checkbox ? {checkbox: {...checkbox, canToggle: snapshot.editing === null}} : {}),
    isActive: sheetId === snapshot.activeSheetId && snapshot.selection.activeCell.row === anchor.row && snapshot.selection.activeCell.col === anchor.col,
    isSelected: sheetId === snapshot.activeSheetId && snapshot.selection.ranges.some(range => isBoundsContained(normalizeBounds(range), bounds)),
    isEditing: snapshot.editing?.sheetId === sheetId && snapshot.editing.cell.row === anchor.row && snapshot.editing.cell.col === anchor.col});
}

export type WorkbookCellReadModel = ReturnType<typeof getWorkbookCellReadModel>;

export function getWorkbookSelectionSpillReadModel(snapshot: WorkbookSessionSnapshot) {
  const workbook = snapshot.workbook, coord = snapshot.selection.activeCell, sheetId = snapshot.activeSheetId;
  const cell = workbook.cell(sheetId, coord);
  const anchor = cell?.spill?.kind === "anchor" ? coord : cell?.spill?.kind === "child" ? cell.spill.anchor : null;
  if (!anchor) return null;
  const spill = workbook.cell(sheetId, anchor)?.spill;
  return spill?.kind === "anchor" ? ownData({coord: {...anchor}, state: {width: spill.width, height: spill.height}}) : null;
}

const MAX_CACHED_CELLS = 50_000;
const MAX_CACHED_BATCHES = 128;
const contentBatchCaches = new WeakMap<object, {cells: number; batches: Map<string, readonly ReturnType<typeof deriveWorkbookCellContentReadModel>[]>}>();
const batchCaches = new WeakMap<WorkbookSessionSnapshot, {cells: number; batches: Map<string, readonly WorkbookCellReadModel[]>}>();

/** Dense region reads share workbook budgets and conditional-format evaluation.
 * Intersecting merges expand the region; each merged anchor appears once. */
export function getWorkbookCellReadModels(snapshot: WorkbookSessionSnapshot, requested: Readonly<RectBounds>, sheetId = snapshot.activeSheetId): readonly WorkbookCellReadModel[] {
  const sheet = snapshot.workbook.sheet(sheetId);
  for (const coord of [requested.topLeft, requested.bottomRight]) {
    if (!Number.isSafeInteger(coord.row) || !Number.isSafeInteger(coord.col) || coord.row < 0 || coord.col < 0
      || coord.row >= sheet.rows || coord.col >= sheet.columns) throw new RangeError("Cell read is outside its worksheet.");
  }
  const bounds = expandBoundsToMergedRegions(sheet, normalizeBounds(requested));
  const key = JSON.stringify([sheetId, bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col]);
  let cache = batchCaches.get(snapshot);
  const cached = cache?.batches.get(key);
  if (cached) return cached;
  let contentCache = contentBatchCaches.get(snapshot.workbook.contentIdentity);
  let content = contentCache?.batches.get(key);
  if (!content) {
    const range = {start: bounds.topLeft, end: bounds.bottomRight};
    const cells = snapshot.workbook.referenceCells([{sheetId, range}])[0].cells;
    const formats = snapshot.workbook.formats(sheetId, range);
    const pivotStyles = new Map<CellKey, NonNullable<WorkbookCellReadModel["pivotTableStyle"]>>(snapshot.workbook.pivotCellStyles(sheetId, range).map(entry => [packCellKey(entry.row, entry.col), entry.pivotTableStyle]));
    const models: ReturnType<typeof deriveWorkbookCellContentReadModel>[] = [];
    for (let index = 0; index < cells.length; index++) {
      const entry = cells[index], coord = {row: entry.row, col: entry.col}, merge = getMergeBounds(sheet, coord);
      if (merge.topLeft.row !== coord.row || merge.topLeft.col !== coord.col) continue;
      models.push(deriveWorkbookCellContentReadModel(snapshot.workbook, coord, sheetId, merge, entry.cell ?? undefined, formats[index], pivotStyles.get(packCellKey(entry.row, entry.col)),
        deriveWorkbookCheckboxReadModel(sheet.dataValidationRules ?? [], sheetId, coord, entry.cell ?? undefined)));
    }
    content = Object.freeze(models);
    if (content.length <= MAX_CACHED_CELLS) {
      if (!contentCache) {contentCache = {cells: 0, batches: new Map()}; contentBatchCaches.set(snapshot.workbook.contentIdentity, contentCache);}
      while (contentCache.batches.size >= MAX_CACHED_BATCHES || contentCache.cells + content.length > MAX_CACHED_CELLS) {
        const oldest = contentCache.batches.entries().next().value!;
        contentCache.cells -= oldest[1].length; contentCache.batches.delete(oldest[0]);
      }
      contentCache.batches.set(key, content); contentCache.cells += content.length;
    }
  }
  const result = Object.freeze(content.map(model => decorateWorkbookCellReadModel(snapshot, model)));
  if (result.length <= MAX_CACHED_CELLS) {
    if (!cache) {cache = {cells: 0, batches: new Map()}; batchCaches.set(snapshot, cache);}
    while (cache.batches.size >= MAX_CACHED_BATCHES || cache.cells + result.length > MAX_CACHED_CELLS) {
      const oldest = cache.batches.entries().next().value!;
      cache.cells -= oldest[1].length; cache.batches.delete(oldest[0]);
    }
    cache.batches.set(key, result); cache.cells += result.length;
  }
  return result;
}

interface RunMergeIndex {
  readonly bounds: RectBounds;
  readonly maxBottom: number;
  readonly left: RunMergeIndex | null;
  readonly right: RunMergeIndex | null;
}
const runMergeIndexes = new WeakMap<WorkbookSheetDetails, RunMergeIndex | null>();

/** One interval tree per captured sheet view. A tall merge occupies one node;
 * subtree bottom bounds keep queries aware of merges starting above the row. */
function runMerges(sheet: WorkbookSheetDetails, requested: RectBounds): RectBounds[] {
  let root = runMergeIndexes.get(sheet);
  if (root === undefined) {
    const sorted = Object.values(sheet.merges ?? {}).map(normalizeBounds).sort((a, b) => a.topLeft.row - b.topLeft.row);
    function build(start: number, end: number): RunMergeIndex | null {
      if (start >= end) return null;
      const mid = Math.floor((start + end) / 2), bounds = sorted[mid];
      const left = build(start, mid), right = build(mid + 1, end);
      return {bounds, maxBottom: Math.max(bounds.bottomRight.row, left?.maxBottom ?? -1, right?.maxBottom ?? -1), left, right};
    }
    root = build(0, sorted.length);
    runMergeIndexes.set(sheet, root);
  }
  const matches: RectBounds[] = [];
  function visit(node: RunMergeIndex | null) {
    if (!node || node.maxBottom < requested.topLeft.row) return;
    visit(node.left);
    if (node.bounds.topLeft.row > requested.bottomRight.row) return;
    if (doBoundsIntersect(node.bounds, requested)) matches.push(node.bounds);
    visit(node.right);
  }
  visit(root);
  return matches;
}

/** Sparse row-major run facts. Absence means no centre-across, content or merge.
 * Follower membership needs no other effective format fields. */
export function getWorkbookCenterAcrossRunFacts(workbook: WorkbookSnapshot, sheetId: string, requested: Readonly<RectBounds>) {
  const sheet = workbook.sheet(sheetId);
  for (const coord of [requested.topLeft, requested.bottomRight]) {
    if (!Number.isSafeInteger(coord.row) || !Number.isSafeInteger(coord.col) || coord.row < 0 || coord.col < 0
      || coord.row >= sheet.rows || coord.col >= sheet.columns) throw new RangeError("Cell read is outside its worksheet.");
  }
  const bounds = normalizeBounds(requested), range = {start: bounds.topLeft, end: bounds.bottomRight};
  // Axis formats reject centre-across (document-axis-formats); record
  // alignment is the complete authored candidate set, without decoding cells.
  const cells = workbook.cellLayoutFacts(sheetId, range);
  const merges = runMerges(sheet, bounds);
  const hasMerges = merges.length > 0;
  // create-candidate-format-reader composes CF last through
  // resolveSpreadsheetTableCellFormat. CF can override align; table styles,
  // generated Pivot styles and theme resolution cannot. decodeConcreteRuleFormat
  // rejects CF centre-across, so rules can only remove authored candidates.
  const alignmentRules = (sheet.conditionalFormats ?? []).filter(rule => rule.format.align !== undefined)
    .flatMap(rule => rule.ranges.map(normalizeBounds));
  const facts: {row: number; col: number; centerAcrossSelection: boolean; hasContent: boolean; isMerged: boolean}[] = [];
  const visited = hasMerges ? new Set<CellKey>() : undefined;
  function read(row: number, col: number, stored: Pick<WorkbookCellLayoutFact, "hasValue" | "align"> | undefined) {
    if (visited) {
      const key = packCellKey(row, col);
      if (visited.has(key)) return;
      visited.add(key);
    }
    const merge = merges.find(bounds => isCoordInBounds(bounds, {row, col}));
    const anchorRow = merge?.topLeft.row ?? row, anchorCol = merge?.topLeft.col ?? col;
    if (anchorRow !== row || anchorCol !== col) {
      const anchor = workbook.cell(sheetId, {row: anchorRow, col: anchorCol});
      stored = anchor && {hasValue: anchor.value !== null, align: anchor.format?.align};
    }
    const hasContent = stored?.hasValue ?? false;
    let centerAcrossSelection = stored?.align === "centerAcrossSelection";
    if (centerAcrossSelection && alignmentRules.some(bounds =>
      anchorRow >= bounds.topLeft.row && anchorRow <= bounds.bottomRight.row
      && anchorCol >= bounds.topLeft.col && anchorCol <= bounds.bottomRight.col)) {
      centerAcrossSelection = workbook.format(sheetId, {row: anchorRow, col: anchorCol}).format?.align === "centerAcrossSelection";
    }
    const isMerged = Boolean(merge && (merge.topLeft.row !== merge.bottomRight.row || merge.topLeft.col !== merge.bottomRight.col));
    if (centerAcrossSelection || hasContent || isMerged) facts.push({row, col, centerAcrossSelection, hasContent, isMerged});
  }
  for (const entry of cells) read(entry.row, entry.col, entry);
  // Merge-covered positions project their anchor, even outside the block.
  for (const extra of merges) {
    const top = Math.max(bounds.topLeft.row, extra.topLeft.row), bottom = Math.min(bounds.bottomRight.row, extra.bottomRight.row);
    const left = Math.max(bounds.topLeft.col, extra.topLeft.col), right = Math.min(bounds.bottomRight.col, extra.bottomRight.col);
    for (let row = top; row <= bottom; row++) for (let col = left; col <= right; col++) {
      if (!visited!.has(packCellKey(row, col))) read(row, col, undefined);
    }
  }
  if (hasMerges) facts.sort((a, b) => a.row - b.row || a.col - b.col);
  return facts;
}

/** Text and effective styling for measurement of an unpublished candidate.
 * Selection, editing and pixels do not participate in this semantic read. */
export function getWorkbookCellTextReadModel(workbook: WorkbookSnapshot, sheetId: string, coord: Readonly<CellCoord>) {
  const sheet = workbook.sheet(sheetId), bounds = getMergeBounds(sheet, coord), anchor = bounds.topLeft;
  const stored = workbook.cell(sheetId, anchor), presentation = workbook.format(sheetId, anchor);
  const checkbox = deriveWorkbookCheckboxReadModel(sheet.dataValidationRules ?? [], sheetId, anchor, stored);
  return ownData({coord: {row: coord.row, col: coord.col}, bounds, ...deriveWorkbookCellText(workbook, sheetId, stored, presentation),
    hidden: presentation.hidden || Boolean(checkbox && checkbox.state !== "invalid"),
    isCovered: coord.row !== anchor.row || coord.col !== anchor.col});
}

function deriveWorkbookCellText(workbook: WorkbookSnapshot, sheetId: string, stored: WorkbookCellSnapshot | undefined, presentation: WorkbookCellFormatSnapshot) {
  let format = presentCellFormat(presentation.format);
  const defaultTextColor = presentation.textColorSource === "default" ? format?.textColor : undefined;
  if (defaultTextColor && format) {
    delete format.textColor;
    if (!Object.keys(format).length) format = undefined;
  }
  const cell = stored || format ? {...stored, input: stored?.input ?? "", value: stored?.value ?? null, format} : undefined;
  // Existing format algorithms take domain error instances. This temporary
  // input never escapes; published cell values remain immutable plain data.
  const value = cell?.value;
  const displayInput = cell && {input: cell.input, source: cell.source, format: cell.format,
    value: value && typeof value === "object" && value.kind === "error" ? new SpreadsheetError(value.type, value.message) : value ?? null};
  const settings = workbook.settings;
  const plainDisplay = presentation.hidden ? {text: ""} : applySheetZeroDisplay(formatCellDisplay(displayInput, settings.locale, settings.dateOrderPreference,
    settings.decimalSeparator, settings.thousandsSeparator, settings.functionLanguage), displayInput, workbook.sheet(sheetId).showZeros);
  const runs = resolveCellTextRuns(cell, plainDisplay, workbook.colorTheme);
  const display: FormattedCellDisplay & {readonly runs?: readonly ResolvedCellTextRun[]} = runs ? {...plainDisplay, runs} : plainDisplay;
  return {cell, display, defaultTextColor, ...getCellDisplayAlignment(displayInput), textColor: getCellDisplayTextColor(displayInput, display, "")};
}
