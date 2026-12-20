import {expect, it} from "vitest";
import {createWorkbookSession, getWorkbookPrintReadModel} from "@msheet/session";
import {buildGridLayoutMetrics} from "@msheet/grid-layout";
import {getCellTextIndentWidth} from "../index";
import {createWorkbookGridWindowInput} from "../workbook-grid-window";
import {buildWorkbookCanvasCells} from "../workbook-canvas-cell-source";
import {getCanvasCellPaintedTextLayout, getCanvasOverflowHiddenGridBoundaries} from "../sheet-canvas-cell-paint";
import type {CanvasCell} from "../sheet-canvas-types";
import {createSheetCanvasPaintCaches} from "../sheet-canvas";
import {CanvasRasterFake} from "./canvas-raster-fake";

it.each([
  {align: "left" as const, level: 2, width: 24},
  {align: "left" as const, level: 2.4, width: 24},
  {align: "left" as const, level: -2, width: 0},
  {align: "left" as const, level: undefined, width: 0},
  {align: "left" as const, level: Number.NaN, width: 0},
  {align: "right" as const, level: 2, width: 24},
  {align: "center" as const, level: 2, width: 0},
])("normalizes authored $align indent $level to $width grid pixels", ({align, level, width}) => {
  expect(getCellTextIndentWidth(align === "center" ? null : align, level)).toBe(width);
});

it.each([
  {name: "rightward icon overflow with a blocker at 114", col: 0, align: "left" as const,
    text: "123456789012", rawClip: {left: 0, width: 114}, left: 20, width: 94,
    anchor: 24, inkLeft: 24, inkRight: 114, hidden: [[0, [96]]]},
  {name: "leftward numeric icon overflow from B1", col: 1, align: "right" as const,
    text: "123456789012345", rawClip: {left: 0, width: 192}, left: 116, width: 76,
    anchor: 188, inkLeft: 116, inkRight: 188, hidden: []},
])("pins grid paint as the print reference for $name", ({col, align, text, rawClip, left, width, anchor, inkLeft, inkRight, hidden}) => {
  const cell: CanvasCell = {
    bounds: {topLeft: {row: 0, col}, bottomRight: {row: 0, col}},
    rect: {left: col * 96, top: 0, width: 96, height: 24}, textClipRect: rawClip,
    displayValue: text, isNumeric: true, textAlign: align, wrapStyle: "overflow",
    font: "400 16px Arial", fontSize: 16, lineHeight: 25, textColor: "#111827",
    verticalAlign: "middle", underline: false, strikethrough: false,
    backgroundColor: null, backgroundPaintLayer: "under-grid",
    iconSet: {iconSet: "3Arrows", iconIndex: 1, showValue: true},
  };
  const ctx = new CanvasRasterFake(16), caches = createSheetCanvasPaintCaches();
  const painted = getCanvasCellPaintedTextLayout(ctx, caches, cell);
  expect(painted.clip).toEqual({left, top: 0, width, height: 24});
  expect(painted.lines).toHaveLength(1);
  expect(painted.lines[0]).toMatchObject({anchorX: anchor, left: inkLeft, right: inkRight, textAlign: align});
  const layout = buildGridLayoutMetrics({rows: 1, cols: 3, defaultColumnWidth: 96, defaultRowHeight: 24,
    columnWidths: col === 0 ? {1: 18} : {}});
  const boundaries = getCanvasOverflowHiddenGridBoundaries(ctx, caches, layout, [cell]);
  expect([...boundaries].map(([row, xs]) => [row, [...xs]])).toEqual(hidden);
});

it.each([
  {displayFormat: '0"xxxxxxxxxxxxxxxxx"', display: "9xxxxxxxxxxxxxxxxx", fontFamily: "Arial", fontSize: 16,
    referenceFontSize: 16, lines: ["9xxxxxxx", "xxxxxxxx", "xx"]},
  {displayFormat: '"iiiiiiiiiiiiiiii"', display: "iiiiiiiiiiiiiiii", fontFamily: "ReflowBrowserFixture", fontSize: 15,
    referenceFontSize: 40 / 3, lines: ["iiiiiii", "iiiiiii", "ii"]},
])("wraps numeric display $display with an icon slot through the session and grid paint path", async ({displayFormat, display, fontFamily, fontSize, referenceFontSize, lines}) => {
  const session = createWorkbookSession({rows: 1, cols: 1}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "9"}]},
      {kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {
        fontFamily, fontSize, wrapStyle: "wrap", displayFormat,
      }}]},
      {kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
        ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], format: {},
        condition: {type: "iconSet", iconSet: "3Arrows", thresholds: [{type: "number", value: 3}, {type: "number", value: 6}], showValue: true},
      }},
      {kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "column", writes: [{index: 0, size: 98}]},
      {kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 0, size: 96}]},
    ]})).status).toBe("committed");
    const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
    const cells = buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 0});
    expect(cells).toHaveLength(1);
    expect(cells[0]).toMatchObject({isNumeric: true, textAlign: "right", displayValue: display, wrapStyle: "wrap", fontSize});
    expect(cells[0].iconSet).toMatchObject({iconSet: "3Arrows", showValue: true});
    const painted = getCanvasCellPaintedTextLayout(new CanvasRasterFake(referenceFontSize), createSheetCanvasPaintCaches(), cells[0]);
    expect(painted.lines.map(line => line.text)).toEqual(lines);
    const print = getWorkbookPrintReadModel(snapshot); expect(print.sheets).toHaveLength(1);
    expect(print.sheets[0].cells).toHaveLength(1);
    expect(print.sheets[0].cells[0]).toMatchObject({isNumeric: true, text: display, textAlign: "right", format: {displayFormat, wrapStyle: "wrap", iconSet: {iconSet: "3Arrows", showValue: true}}});
  } finally {session.dispose();}
});
