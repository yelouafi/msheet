import {isCoordInBounds, normalizeBounds} from "@msheet/core/bounds";
import type {CellFormat} from "@msheet/core/types";
import {getWorkbookCellTextReadModel, type WorkbookRowHeightResolver, type WorkbookAutomaticRowHeight} from "@msheet/session/runtime";
import {DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
import {getCanvasCellFontFamily, getCanvasCellFontStyle, getCanvasCellFontWeight, getCanvasCellLineHeight,
  getCanvasCellTextSize, getCanvasCellWrapStyle, getCanvasCellIndentLevel} from "./sheet-canvas-cell-style";
import {SHEET_CELL_PADDING_X, SHEET_CELL_PADDING_Y, SHEET_CELL_INDENT_WIDTH} from "./sheet-canvas-types";

/** Browser hosts render this hidden measurement element mechanically. */
export interface WorkbookTextMeasurementViewModel {
  readonly text: string;
  readonly availableTextWidth: number;
  readonly wrapStyle: "wrap";
  readonly style: Readonly<Record<string, string>>;
  readonly contentStyle: Readonly<Record<string, string>>;
}
export interface WorkbookRowHeightMeasurementHost {
  measureText(model: WorkbookTextMeasurementViewModel): {readonly height: number} | null;
  yieldExecution(): Promise<void>;
}

/** Propose durable dimensions for a candidate, without publishing or dispatching.
 * Provenance supplied by runtime follows exact undo/redo, rather than a mutable
 * renderer map whose row numbers drift across history and structural edits. */
export function createWorkbookRowHeightResolver(host: WorkbookRowHeightMeasurementHost): WorkbookRowHeightResolver {
  return async ({candidate, command, automaticRows, structure, isCanceled}) => {
    const previous = new Map<string, WorkbookAutomaticRowHeight>();
    for (const row of automaticRows) {
      let index = row.row, removed = false;
      for (const change of structure) {
        if (change.sheetId !== row.sheetId || change.axis !== "row" || change.lane) continue;
        if (change.operation === "insert") {if (index >= change.index) index += change.count;}
        else if (index >= change.index && index < change.index + change.count) {removed = true; break;}
        else if (index >= change.index + change.count) index -= change.count;
      }
      if (!removed) previous.set(`${row.sheetId}:${index}`, {...row, row: index});
    }
    const commands = command?.kind === "workbook.batch" ? command.commands : command ? [command] : [];
    // Explicit manual dimensions establish a new minimum, even when a user
    // enters the same size as the previously measured automatic height.
    for (const [offset, next] of commands.entries()) if (next.kind === "sheet.setDimensions" && next.axis === "row") {
      for (const write of next.writes) {
        let row: number | null = write.index;
        for (const later of commands.slice(offset + 1)) {
          if (row === null || later.kind !== "sheet.spliceAxis" || later.sheetId !== next.sheetId || later.axis !== "row") continue;
          if (later.operation === "insert") {if (row >= later.index) row += later.count;}
          else if (row >= later.index && row < later.index + later.count) row = null;
          else if (row >= later.index + later.count) row -= later.count;
        }
        if (row !== null) previous.delete(`${next.sheetId}:${row}`);
      }
    }
    const updates: Array<{sheetId: string; writes: Array<{index: number; size: number | null}>}> = [];
    const retained: WorkbookAutomaticRowHeight[] = [];
    let work = 0, traversed = 0;
    for (const info of candidate.sheets) {
      const sheet = candidate.sheet(info.id), bases = new Map<number, number | null>(), heights = new Map<number, number>();
      for (const old of previous.values()) if (old.sheetId === sheet.id && old.row < sheet.rows && sheet.rowHeights[old.row] === old.size) {
        bases.set(old.row, old.baseSize); heights.set(old.row, old.baseSize ?? DEFAULT_ROW_HEIGHT);
      }
      const conditionalRanges = (sheet.conditionalFormats ?? []).filter(rule => mayRequireHeight(rule.format))
        .flatMap(rule => rule.ranges.map(normalizeBounds));
      const cells = candidate.nonBlankCells(sheet.id, [{start: {row: 0, col: 0}, end: {row: sheet.rows - 1, col: sheet.columns - 1}}], undefined,
        {formatFields: ["wrapStyle", "fontSize"], multilineText: true, multilineDisplayFormat: true,
          includeRanges: conditionalRanges.map(bounds => ({start: bounds.topLeft, end: bounds.bottomRight}))});
      for (const entry of cells) {
        if (isCanceled()) return {updates: [], automaticRows: []};
        if (++traversed % 2048 === 0) {await host.yieldExecution(); if (isCanceled()) return {updates: [], automaticRows: []};}
        if (!mayRequireHeight(entry.cell.format) && !hasLineBreak(entry.cell.value)
          && !conditionalRanges.some(bounds => isCoordInBounds(bounds, entry))) continue;
        if (++work % 128 === 0) {await host.yieldExecution(); if (isCanceled()) return {updates: [], automaticRows: []};}
        const model = getWorkbookCellTextReadModel(candidate, sheet.id, entry);
        if (model.isCovered || model.hidden || model.bounds.topLeft.row !== model.bounds.bottomRight.row || !model.display.text
          || model.bounds.topLeft.col === model.bounds.bottomRight.col && sheet.hiddenColumns[entry.col]) continue;
        const row = entry.row, cell = model.cell, text = model.display.text;
        const baseSize = bases.has(row) ? bases.get(row)! : sheet.rowHeights[row] ?? null;
        const base = baseSize ?? DEFAULT_ROW_HEIGHT, lineHeight = getCanvasCellLineHeight(cell);
        let required = base;
        if (getCanvasCellWrapStyle(cell) === "wrap") {
          let width = 0;
          for (let col = model.bounds.topLeft.col; col <= model.bounds.bottomRight.col; col++)
            if (!sheet.hiddenColumns[col]) width += sheet.columnWidths[col] ?? DEFAULT_COL_WIDTH;
          if (width === 0) continue;
          const indent = getCanvasCellIndentLevel(cell) * SHEET_CELL_INDENT_WIDTH;
          const availableTextWidth = Math.max(0, width - SHEET_CELL_PADDING_X * 2 - indent);
          const measured = host.measureText({text, availableTextWidth, wrapStyle: "wrap",
            style: {position: "fixed", left: "-99999px", top: "0", visibility: "hidden", pointerEvents: "none",
              display: "inline-flex", boxSizing: "content-box", width: `${availableTextWidth}px`, height: "auto",
              minWidth: "0", minHeight: "0", maxHeight: "none", overflow: "visible",
              fontFamily: getCanvasCellFontFamily(cell), fontSize: `${getCanvasCellTextSize(cell)}px`,
              fontWeight: `${getCanvasCellFontWeight(cell)}`, fontStyle: getCanvasCellFontStyle(cell), lineHeight: `${lineHeight}px`,
              paddingLeft: `${SHEET_CELL_PADDING_X + indent}px`, paddingRight: `${SHEET_CELL_PADDING_X}px`,
              paddingTop: `${SHEET_CELL_PADDING_Y}px`, paddingBottom: `${SHEET_CELL_PADDING_Y}px`},
            contentStyle: {width: "100%", whiteSpace: "pre-wrap", overflowWrap: "anywhere", lineHeight: `${lineHeight}px`}});
          if (measured === null) {
            // Lack of a host measurement cannot shrink a previously measured row.
            required = sheet.rowHeights[row] ?? base;
          } else {
            if (!Number.isFinite(measured.height) || measured.height < 0 || measured.height > Number.MAX_SAFE_INTEGER)
              throw new RangeError("Text measurement must return a finite nonnegative height.");
            required = Math.max(base, Math.ceil(measured.height));
          }
        } else {
          const lines = Math.max(1, text.split(/\r?\n/).length);
          required = Math.max(base + (lines - 1) * lineHeight, lineHeight + SHEET_CELL_PADDING_Y * 2);
        }
        if (required > base || bases.has(row)) {
          bases.set(row, baseSize); heights.set(row, Math.max(heights.get(row) ?? base, required));
        }
      }
      const writes: Array<{index: number; size: number | null}> = [];
      for (const [row, height] of heights) {
        const baseSize = bases.get(row)!, size = height > (baseSize ?? DEFAULT_ROW_HEIGHT) ? height : baseSize;
        if ((sheet.rowHeights[row] ?? null) !== size) writes.push({index: row, size});
        if (size !== null && height > (baseSize ?? DEFAULT_ROW_HEIGHT)) retained.push({sheetId: sheet.id, row, baseSize, size});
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
