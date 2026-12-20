import {getCellTextIndentSide, getCellTextIndentWidth} from "./cell-text-line-layout";
import {createCenterAcrossRunWidthReader} from "./center-across-run-width";
import {getCanvasRichTextLines} from "./sheet-canvas-rich-text";
import {getWorkbookTextMeasurementSegments} from "./workbook-text-measurement";
import {plainCenter} from "./center-across-selection";
import {getWorkbookCellTextReadModel, type WorkbookHeaderAutoFitResolver} from "@msheet/session/runtime";
import {DEFAULT_COL_WIDTH} from "@msheet/core/spreadsheet-defaults";
import {getCanvasCellFontFamily, getCanvasCellFontStyle, getCanvasCellFontWeight, getCanvasCellLineHeight,
  resolveCanvasCellTextSegments, getCanvasCellTextSize, getCanvasCellWrapStyle, getCanvasCellIndentLevel} from "./sheet-canvas-cell-style";
import {SHEET_CELL_PADDING_X, SHEET_CELL_PADDING_Y} from "./sheet-canvas-types";
import type {WorkbookTextMeasurementViewModel} from "./workbook-row-height-resolver";

export function createWorkbookHeaderAutoFitResolver(host: {
  measureText(model: WorkbookTextMeasurementViewModel): {width: number; height: number} | null;
  yieldExecution(): Promise<void>;
}): WorkbookHeaderAutoFitResolver {
  return async ({workbook, sheetId, axis, bands, isCanceled}) => {
    const sheet = workbook.sheet(sheetId), horizontal = axis === "column", sizes = new Map<number, number>();
    const ranges = bands.map(band => horizontal
      ? {start: {row: 0, col: band.start}, end: {row: sheet.rows - 1, col: band.end}}
      : {start: {row: band.start, col: 0}, end: {row: band.end, col: sheet.columns - 1}});
    let work = 0;
    let runWidth: ReturnType<typeof createCenterAcrossRunWidthReader> | undefined;
    for (const entry of workbook.nonBlankCells(sheetId, ranges)) {
      if (isCanceled()) return [];
      if (++work >= 128) {work -= 128; await host.yieldExecution(); if (isCanceled()) return [];}
      const model = getWorkbookCellTextReadModel(workbook, sheetId, entry), bounds = model.bounds;
      if (model.isCovered || model.hidden || !model.display.text
        || (horizontal ? bounds.topLeft.col !== bounds.bottomRight.col : bounds.topLeft.row !== bounds.bottomRight.row)) continue;
      const cell = model.cell, index = horizontal ? entry.col : entry.row;
      const indentSide = getCellTextIndentSide(model.textAlign, cell?.format?.align);
      const indent = getCellTextIndentWidth(indentSide, getCanvasCellIndentLevel(cell)), lineHeight = getCanvasCellLineHeight(cell);
      const wrap = !horizontal && getCanvasCellWrapStyle(cell) === "wrap";
      const segments = model.display.runs ? resolveCanvasCellTextSegments(cell, model.display.runs, "", false, 1) : undefined;
      if (!horizontal && !wrap && segments) {
        const height = getCanvasRichTextLines(model.display.text, segments, lineHeight).reduce((sum, line) => sum + line.lineHeight, 0);
        const size = sheet.defaultRowHeight + height - getCanvasCellLineHeight(undefined);
        sizes.set(index, Math.max(sizes.get(index) ?? sheet.defaultRowHeight, Math.ceil(size)));
        continue;
      }
      let width = 0;
      if (wrap) for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col++)
        if (!sheet.hiddenColumns[col]) width += sheet.columnWidths[col] ?? DEFAULT_COL_WIDTH;
      if (wrap && model.centerAcrossSelection && bounds.topLeft.col === bounds.bottomRight.col && !plainCenter(cell?.format)) {
        runWidth ??= createCenterAcrossRunWidthReader(workbook, sheetId, cellsRead => {work += cellsRead / 64;});
        width = runWidth(entry.row, entry.col) ?? width;
        if (work >= 128) {work -= 128; await host.yieldExecution();}
        if (isCanceled()) return [];
      }
      const availableTextWidth = Math.max(0, width - 2 * SHEET_CELL_PADDING_X - indent);
      const measured = host.measureText({text: model.display.text, ...(segments ? {segments: getWorkbookTextMeasurementSegments(segments)} : {}), availableTextWidth, wrapStyle: wrap ? "wrap" : "overflow",
        style: {position: "fixed", left: "-99999px", top: "0", visibility: "hidden", pointerEvents: "none", display: "inline-flex",
          boxSizing: "content-box", width: wrap ? `${availableTextWidth}px` : "max-content", height: "auto", minWidth: "0", minHeight: "0",
          maxWidth: "none", maxHeight: "none", overflow: "visible", fontFamily: getCanvasCellFontFamily(cell), fontSize: `${getCanvasCellTextSize(cell)}px`,
          fontWeight: `${getCanvasCellFontWeight(cell)}`, fontStyle: getCanvasCellFontStyle(cell), lineHeight: `${lineHeight}px`,
          paddingLeft: `${SHEET_CELL_PADDING_X + (indentSide === "left" ? indent : 0)}px`,
          paddingRight: `${SHEET_CELL_PADDING_X + (indentSide === "right" ? indent : 0)}px`,
          paddingTop: `${SHEET_CELL_PADDING_Y}px`, paddingBottom: `${SHEET_CELL_PADDING_Y}px`},
        contentStyle: {width: wrap ? "100%" : "max-content", whiteSpace: wrap ? "pre-wrap" : "pre", overflowWrap: wrap ? "anywhere" : "normal", lineHeight: segments ? "0" : `${lineHeight}px`}});
      // Failed host measurement must not replace content dimensions with an empty-cell default.
      if (measured === null) return [];
      const measuredSize = horizontal ? measured.width : measured.height;
      if (!Number.isFinite(measuredSize) || measuredSize < 0 || measuredSize > Number.MAX_SAFE_INTEGER) throw new RangeError("Invalid auto-fit text measurement.");
      // Host height includes padding; row growth is relative to the standard font box.
      const size = horizontal ? measuredSize
        : sheet.defaultRowHeight + (measuredSize - getCanvasCellLineHeight(undefined) - SHEET_CELL_PADDING_Y * 2);
      sizes.set(index, Math.max(sizes.get(index) ?? (horizontal ? 30 : sheet.defaultRowHeight), Math.ceil(size)));
    }
    const writes: {index: number; size: number}[] = [];
    for (const band of bands) for (let index = band.start; index <= band.end; index++) {
      if (isCanceled()) return [];
      if (++work >= 2048) {work -= 2048; await host.yieldExecution(); if (isCanceled()) return [];}
      writes.push({index, size: sizes.get(index) ?? (horizontal ? DEFAULT_COL_WIDTH : sheet.defaultRowHeight)});
    }
    return writes;
  };
}
