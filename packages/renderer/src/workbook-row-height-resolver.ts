import {getCellTextIndentSide, getCellTextIndentWidth} from "./cell-text-line-layout";
import {createCenterAcrossRunWidthReader} from "./center-across-run-width";
import {plainCenter} from "./center-across-selection";
import {getCanvasRichTextLines} from "./sheet-canvas-rich-text";
import {getWorkbookTextMeasurementSegments} from "./workbook-text-measurement";
import {splitCanvasTextLines} from "./sheet-canvas-text";
import {isCoordInBounds, normalizeBounds} from "@msheet/core/bounds";
import type {CellFormat, CellRange} from "@msheet/core/types";
import {getWorkbookCellTextReadModel, type WorkbookRowHeightResolver, type WorkbookAutomaticRowHeight} from "@msheet/session/runtime";
import {DEFAULT_COL_WIDTH} from "@msheet/core/spreadsheet-defaults";
import {getCanvasCellFontFamily, getCanvasCellFontStyle, getCanvasCellFontWeight, getCanvasCellLineHeight,
  resolveCanvasCellTextSegments, getCanvasCellTextSize, getCanvasCellWrapStyle, getCanvasCellIndentLevel} from "./sheet-canvas-cell-style";
import {SHEET_CELL_PADDING_X, SHEET_CELL_PADDING_Y} from "./sheet-canvas-types";

/** Browser hosts render this hidden measurement element mechanically. */
export interface WorkbookTextMeasurementViewModel {
  readonly text: string;
  readonly segments?: readonly {readonly text: string; readonly style: Readonly<Record<string, string>>}[];
  readonly availableTextWidth: number;
  readonly wrapStyle: "wrap" | "overflow";
  readonly style: Readonly<Record<string, string>>;
  readonly contentStyle: Readonly<Record<string, string>>;
}
export interface WorkbookRowHeightMeasurementHost {
  measureText(model: WorkbookTextMeasurementViewModel): {readonly height: number} | null;
  yieldExecution(): Promise<void>;
  now?(): number;
}

/** Propose durable dimensions for a candidate, without publishing or dispatching.
 * Provenance supplied by runtime follows exact undo/redo, rather than a mutable
 * renderer map whose row numbers drift across history and structural edits. */
export function createWorkbookRowHeightResolver(host: WorkbookRowHeightMeasurementHost): WorkbookRowHeightResolver {
  return async ({candidate, automaticRows, isCanceled}) => {
    // Finish the preceding command-preparation task before synchronous candidate
    // scanning, so measurement and publication do not extend the same long task.
    await host.yieldExecution();
    if (isCanceled()) return {updates: [], automaticRows: []};
    const previous = new Map(automaticRows.map(row => [`${row.sheetId}:${row.row}`, row]));
    const updates: Array<{sheetId: string; writes: Array<{index: number; size: number | null}>}> = [];
    const retained: WorkbookAutomaticRowHeight[] = [];
    let work = 0, traversed = 0;
    for (const info of candidate.sheets) {
      const sheet = candidate.sheet(info.id), bases = new Map<number, number | null>(), heights = new Map<number, number>();
      for (const old of previous.values()) if (old.sheetId === sheet.id && old.row < sheet.rows && sheet.rowHeights[old.row] === old.size) {
        bases.set(old.row, old.baseSize); heights.set(old.row, old.baseSize ?? sheet.defaultRowHeight);
      }
      const conditionalRanges = (sheet.conditionalFormats ?? []).filter(rule => mayRequireHeight(rule.format))
        .flatMap(rule => rule.ranges.flatMap(range => {
          const bounds = clipRuleRangeToGrid(range, sheet);
          return bounds ? [bounds] : [];
        }));
      const scanStarted = host.now?.();
      const cells = candidate.nonBlankCells(sheet.id, [{start: {row: 0, col: 0}, end: {row: sheet.rows - 1, col: sheet.columns - 1}}], undefined,
        {formatFields: ["wrapStyle", "fontSize"], multilineText: true, multilineDisplayFormat: true, richText: true,
          includeRanges: conditionalRanges.map(bounds => ({start: bounds.topLeft, end: bounds.bottomRight}))});
      // A cold sparse-filter scan must not extend the following measurement
      // and publication task. Let input and an observed frame run between them.
      if (scanStarted !== undefined && host.now!() - scanStarted >= 8) {
        await host.yieldExecution();
        if (isCanceled()) return {updates: [], automaticRows: []};
      }
      let runWidth: ReturnType<typeof createCenterAcrossRunWidthReader> | undefined;
      for (const entry of cells) {
        if (isCanceled()) return {updates: [], automaticRows: []};
        if (++traversed % 2048 === 0) {await host.yieldExecution(); if (isCanceled()) return {updates: [], automaticRows: []};}
        if (!mayRequireHeight(candidate.authoredFormat(sheet.id, entry)) && entry.cell.richText === undefined && !hasLineBreak(entry.cell.value)
          && !conditionalRanges.some(bounds => isCoordInBounds(bounds, entry))) continue;
        if (++work >= 128) {work -= 128; await host.yieldExecution(); if (isCanceled()) return {updates: [], automaticRows: []};}
        const model = getWorkbookCellTextReadModel(candidate, sheet.id, entry);
        if (model.isCovered || model.hidden || model.bounds.topLeft.row !== model.bounds.bottomRight.row || !model.display.text
          || model.bounds.topLeft.col === model.bounds.bottomRight.col && sheet.hiddenColumns[entry.col]) continue;
        const row = entry.row, cell = model.cell, text = model.display.text;
        const baseSize = bases.has(row) ? bases.get(row)! : sheet.rowHeights[row] ?? null;
        const base = baseSize ?? sheet.defaultRowHeight, lineHeight = getCanvasCellLineHeight(cell);
        const segments = model.display.runs ? resolveCanvasCellTextSegments(cell, model.display.runs, "", false, 1) : undefined;
        let required = base;
        if (getCanvasCellWrapStyle(cell) === "wrap") {
          let width = 0;
          for (let col = model.bounds.topLeft.col; col <= model.bounds.bottomRight.col; col++)
            if (!sheet.hiddenColumns[col]) width += sheet.columnWidths[col] ?? DEFAULT_COL_WIDTH;
          if (model.centerAcrossSelection && model.bounds.topLeft.col === model.bounds.bottomRight.col && !plainCenter(cell?.format)) {
            runWidth ??= createCenterAcrossRunWidthReader(candidate, sheet.id, cellsRead => {work += cellsRead / 64;});
            width = runWidth(row, entry.col) ?? width;
            // One work unit per 64 cells read; retain fractional work across
            // yields before measuring or publishing any dimensions.
            if (work >= 128) {work -= 128; await host.yieldExecution();}
            if (isCanceled()) return {updates: [], automaticRows: []};
          }
          if (width === 0) continue;
          const indentSide = getCellTextIndentSide(model.textAlign, cell?.format?.align);
          const indent = getCellTextIndentWidth(indentSide, getCanvasCellIndentLevel(cell));
          const availableTextWidth = Math.max(0, width - SHEET_CELL_PADDING_X * 2 - indent);
          const measured = host.measureText({text, ...(segments ? {segments: getWorkbookTextMeasurementSegments(segments)} : {}), availableTextWidth, wrapStyle: "wrap",
            style: {position: "fixed", left: "-99999px", top: "0", visibility: "hidden", pointerEvents: "none",
              display: "inline-flex", boxSizing: "content-box", width: `${availableTextWidth}px`, height: "auto",
              minWidth: "0", minHeight: "0", maxHeight: "none", overflow: "visible",
              fontFamily: getCanvasCellFontFamily(cell), fontSize: `${getCanvasCellTextSize(cell)}px`,
              fontWeight: `${getCanvasCellFontWeight(cell)}`, fontStyle: getCanvasCellFontStyle(cell), lineHeight: `${lineHeight}px`,
              paddingLeft: `${SHEET_CELL_PADDING_X + (indentSide === "left" ? indent : 0)}px`,
              paddingRight: `${SHEET_CELL_PADDING_X + (indentSide === "right" ? indent : 0)}px`,
              paddingTop: `${SHEET_CELL_PADDING_Y}px`, paddingBottom: `${SHEET_CELL_PADDING_Y}px`},
            contentStyle: {width: "100%", whiteSpace: "pre-wrap", overflowWrap: "anywhere", lineHeight: segments ? "0" : `${lineHeight}px`}});
          if (measured === null) {
            // Lack of a host measurement cannot shrink a previously measured row.
            required = sheet.rowHeights[row] ?? base;
          } else {
            if (!Number.isFinite(measured.height) || measured.height < 0 || measured.height > Number.MAX_SAFE_INTEGER)
              throw new RangeError("Text measurement must return a finite nonnegative height.");
            required = Math.max(base, Math.ceil(sheet.defaultRowHeight + (measured.height - getCanvasCellLineHeight(undefined) - SHEET_CELL_PADDING_Y * 2)));
          }
        } else {
          const height = segments ? getCanvasRichTextLines(text, segments, lineHeight).reduce((sum, line) => sum + line.lineHeight, 0)
            : Math.max(1, splitCanvasTextLines(text).length) * lineHeight;
          required = Math.max(base, sheet.defaultRowHeight + height - getCanvasCellLineHeight(undefined));
        }
        if (required > base || bases.has(row)) {
          bases.set(row, baseSize); heights.set(row, Math.max(heights.get(row) ?? base, required));
        }
      }
      const writes: Array<{index: number; size: number | null}> = [];
      for (const [row, height] of heights) {
        const baseSize = bases.get(row)!, size = height > (baseSize ?? sheet.defaultRowHeight) ? height : baseSize;
        if ((sheet.rowHeights[row] ?? null) !== size) writes.push({index: row, size});
        if (size !== null && height > (baseSize ?? sheet.defaultRowHeight)) retained.push({sheetId: sheet.id, row, baseSize, size});
      }
      if (writes.length) updates.push({sheetId: sheet.id, writes});
    }
    return {updates, automaticRows: retained};
  };
}

function hasLineBreak(value: unknown): boolean {return typeof value === "string" && /[\r\n]/.test(value);}
function mayRequireHeight(format: Readonly<CellFormat> | undefined): boolean {
  return format?.wrapStyle === "wrap" || format?.fontSize !== undefined
    || hasLineBreak(format?.displayFormat);
}

/** Authored worksheet coverage may extend past the finite grid. Geometry reads
 * only its visible intersection, without changing the rule or formula basis. */
function clipRuleRangeToGrid(range: Readonly<CellRange>, sheet: {readonly rows: number; readonly columns: number}) {
  const {topLeft, bottomRight} = normalizeBounds(range);
  const end = {row: Math.min(bottomRight.row, sheet.rows - 1), col: Math.min(bottomRight.col, sheet.columns - 1)};
  return topLeft.row > end.row || topLeft.col > end.col ? null : {topLeft, bottomRight: end};
}
