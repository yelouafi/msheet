import { describe, expect, it } from "vitest";
import { createWorkbookSession } from "@msheet/session";
import { createWorkbookGridFrame } from "../workbook-grid-frame";
import { createGridViewportCanvasModel, createGridViewportCanvasSurfaceController, paintGridViewportFrameContext } from "../grid-viewport-canvas";
import { createSheetCanvasPaintCaches } from "../sheet-canvas";
import { CanvasRasterFake } from "./canvas-raster-fake";

const sheetId = "sheet-1";
const chrome = {rowHeaderWidth: 50, columnHeaderHeight: 24};
const longText = "A heading long enough to cross several visible gridlines";
function surface(cached = true) {
  const canvas = new CanvasRasterFake();
  const overlayCanvas = new CanvasRasterFake();
  const controller = createGridViewportCanvasSurfaceController({canvas,
    ...(cached ? {overlayCanvas} : {createCacheCanvas: () => {return new CanvasRasterFake();}}),
  });
  return {canvas, controller};
}
function model(session: ReturnType<typeof createWorkbookSession>, scrollLeft = 0, overscan = 240) {
  const {frame, foregroundCacheKey} = createWorkbookGridFrame(session.snapshot(),
    // Stay inside the sheet: leading outer edges have a separate pre-existing repaint discrepancy.
    {width: 350, height: 72, scrollLeft, scrollTop: 1}, {chrome, overscan: {x: overscan, y: 0}});
  return createGridViewportCanvasModel({frameModel: frame, foregroundCacheKey});
}
function expectFullPixels(actual: CanvasRasterFake, next: ReturnType<typeof model>) {
  const fresh = surface();
  fresh.controller.paint({model: next, paintCacheKey: "font"});
  expect(actual.width).toBe(350);
  expect(actual.height).toBe(72);
  expect(actual.pixels).toHaveLength(25200);
  expect(actual.pixels).toEqual(fresh.canvas.pixels);
}
function pixel(canvas: CanvasRasterFake, x: number, y: number) {return canvas.pixels[(y + 24) * canvas.width + x + 50];}

describe("overflow gridlines across viewport paints", () => {
  it("takes full paints for content edits and restores gridlines on clear, neighbour edit and editing state", async () => {
    const session = createWorkbookSession({rows: 2, cols: 10}, error => {throw error;});
    try {
      const target = surface();
      const empty = model(session);
      target.controller.paint({model: empty, paintCacheKey: "font"});
      expect(pixel(target.canvas, 100, 1)).toBe("#e5e7eb");
      const write = async (col: number, input: string) => {
        expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col, input}]})).status).toBe("committed");
      };
      await write(0, longText);
      const long = model(session);
      expect(long.foregroundCacheKey).not.toBe(empty.foregroundCacheKey);
      target.controller.paint({model: long, paintCacheKey: "font"});
      expectFullPixels(target.canvas, long);
      expect(pixel(target.canvas, 100, 1)).toBe("#fff");
      expect(pixel(target.canvas, 100, 25)).toBe("#e5e7eb"); // Other rows retain the boundary.
      // A background fill alone is not an overflow blocker.
      expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 1, format: {bgColor: "#ffff00"}}]})).status).toBe("committed");
      const filled = model(session);
      expect(filled.foregroundCacheKey).not.toBe(long.foregroundCacheKey);
      target.controller.paint({model: filled, paintCacheKey: "font"});
      expectFullPixels(target.canvas, filled);
      expect(pixel(target.canvas, 100, 1)).toBe("#ffff00");
      await session.undo(); // Remove the fill before checking restored grid pixels.
      await write(1, '=""');
      const blocked = model(session);
      expect(blocked.foregroundCacheKey).not.toBe(filled.foregroundCacheKey);
      expect(blocked.frameModel.cellPanes).toHaveLength(1);
      expect(blocked.frameModel.cellPanes[0].cells).toHaveLength(12);
      expect(blocked.frameModel.cellPanes[0].cells[0].textClipRect).toEqual({left: 0, width: 100});
      target.controller.paint({model: blocked, paintCacheKey: "font"});
      expectFullPixels(target.canvas, blocked);
      expect(pixel(target.canvas, 100, 1)).toBe("#e5e7eb");
      await write(1, "");
      const unblocked = model(session);
      target.controller.paint({model: unblocked, paintCacheKey: "font"});
      expect(pixel(target.canvas, 100, 1)).toBe("#fff");
      session.beginEdit();
      const editing = model(session);
      expect(editing.foregroundCacheKey).not.toBe(unblocked.foregroundCacheKey);
      expect(editing.frameModel.cellPanes[0].cells[0].displayValue).toBe("");
      target.controller.paint({model: editing, paintCacheKey: "font"});
      expectFullPixels(target.canvas, editing);
      expect(pixel(target.canvas, 100, 1)).toBe("#e5e7eb");
      session.cancelEdit();
      await write(0, "");
      const cleared = model(session);
      expect(cleared.foregroundCacheKey).not.toBe(editing.foregroundCacheKey);
      target.controller.paint({model: cleared, paintCacheKey: "font"});
      expectFullPixels(target.canvas, cleared);
      expect(pixel(target.canvas, 100, 1)).toBe("#e5e7eb");
    } finally {session.dispose();}
  });

  it.each([
    {align: "left" as const, col: 0, scrolls: [10, 110, 10], hiddenXs: [290, 90]},
    {align: "right" as const, col: 4, scrolls: [110, 10, 110], hiddenXs: [90, 290]},
    {align: "center" as const, col: 2, scrolls: [10, 110, 10], hiddenXs: [290, 90]},
  ])("matches full pixels for $align overflow scrolling both ways with cached and exposed boundaries", async ({align, col, scrolls, hiddenXs}) => {
    const session = createWorkbookSession({rows: 2, cols: 12}, error => {throw error;});
    try {
      expect((await session.execute({kind: "workbook.batch", commands: [
        {kind: "cells.write", sheetId, writes: [{row: 0, col, input: longText}]},
        {kind: "cells.format", sheetId, writes: [{row: 0, col, format: {align}}]},
      ]})).status).toBe("committed");
      await session.selectCell(sheetId, {row: 1, col: 8}); // Keep the selection overlay away from the text pixels.
      for (const cached of [true, false]) {
        const target = surface(cached);
        const first = model(session, scrolls[0]);
        target.controller.paint({model: first, paintCacheKey: "font"});
        for (const [index, scroll] of scrolls.slice(1).entries()) {
          const next = model(session, scroll);
          expect(next.foregroundCacheKey).toBe(first.foregroundCacheKey);
          target.controller.paint({model: next, paintCacheKey: "font"});
          // x=290 is in the newly exposed right strip; x=90 in the newly exposed left strip.
          // Both are outside the owner's cell in this direction, inside its overflowing text box.
          expect(pixel(target.canvas, hiddenXs[index], 12)).toBe("#000000");
          if (cached) {
            expectFullPixels(target.canvas, next);
            expect(pixel(target.canvas, hiddenXs[index], 1)).toBe("#fff");
          }
          else {
            const fresh = surface(false);
            fresh.controller.paint({model: next, paintCacheKey: "font"});
            expect(target.canvas.pixels).toHaveLength(25200);
            expect(target.canvas.pixels).toEqual(fresh.canvas.pixels);
          }
        }
      }
    } finally {session.dispose();}
  });

  it("uses all pane owners when only a neighbour background is repainted, including the leading seam", async () => {
    const session = createWorkbookSession({rows: 2, cols: 10}, error => {throw error;});
    try {
      expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: longText}]})).status).toBe("committed");
      const first = model(session), target = surface();
      target.controller.paint({model: first, paintCacheKey: "font"});
      // Supported renderer background-only update under an unchanged content key.
      const next = {...first, frameModel: {...first.frameModel,
        cellPanes: first.frameModel.cellPanes.map(pane => ({...pane, cells: pane.cells.map(cell =>
          cell.bounds.topLeft.col === 1 ? {...cell, backgroundColor: "#ffff00"} : cell)})),
      }};
      target.controller.paint({model: next, paintCacheKey: "font"});
      expectFullPixels(target.canvas, next);
      expect(pixel(target.canvas, 100, 1)).toBe("#ffff00");
      expect(pixel(target.canvas, 200, 1)).toBe("#fff");
    } finally {session.dispose();}
  });

  it("paints overflow from an off-screen owner inside overscan and suppresses nothing beyond overscan", async () => {
    const session = createWorkbookSession({rows: 2, cols: 20}, error => {throw error;});
    try {
      expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: longText}]})).status).toBe("committed");
      const inside = model(session, 120), target = surface();
      expect(inside.frameModel.cellPanes).toHaveLength(1);
      expect(inside.frameModel.cellPanes[0].cells.filter(cell => cell.displayValue !== "")).toHaveLength(1);
      target.controller.paint({model: inside, paintCacheKey: "font"});
      expect(pixel(target.canvas, 80, 1)).toBe("#fff"); // sheet x=200, owner entirely off-screen.
      expect(target.canvas.texts).toEqual([{text: longText, x: -116, align: "left"}]);
      // Fresh pass, so this does not exercise/fix the documented stale-scroll cache gap.
      const outside = model(session, 400), fresh = surface();
      expect(outside.frameModel.cellPanes[0].cells.filter(cell => cell.displayValue !== "")).toHaveLength(0);
      fresh.controller.paint({model: outside, paintCacheKey: "font"});
      expect(fresh.canvas.texts).toHaveLength(0);
      expect(pixel(fresh.canvas, 100, 1)).toBe("#e5e7eb");
    } finally {session.dispose();}
  });

  it("draws explicit borders across suppressed gridlines in the uncached fallback", async () => {
    const session = createWorkbookSession({rows: 2, cols: 10}, error => {throw error;});
    try {
      expect((await session.execute({kind: "workbook.batch", commands: [
        {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: longText}]},
        {kind: "cells.borders", sheetId, writes: [{row: 0, col: 0, side: "right", style: {color: "#ff0000", width: 1, lineStyle: "solid"}}]},
      ]})).status).toBe("committed");
      await session.selectCell(sheetId, {row: 1, col: 2});
      const next = model(session);
      const borders = next.frameModel.overlayCommandGroups.flat().filter(item => item.command.kind === "line" && item.command.color === "#ff0000");
      expect(borders).toHaveLength(1);
      expect(borders[0].command).toMatchObject({kind: "line", axis: "vertical", rect: {left: 100, top: 1, width: 1, height: 24}});
      const canvas = new CanvasRasterFake(); canvas.width = 350; canvas.height = 72;
      paintGridViewportFrameContext({ctx: canvas, frameModel: next.frameModel, paintCaches: createSheetCanvasPaintCaches()});
      expect(pixel(canvas, 100, 1)).toBe("#ff0000");
      expect(canvas.paints.filter(p => p.color === "#e5e7eb" && p.width === 1 && p.top === 23).map(p => p.left)).toEqual([550, 650]);
    } finally {session.dispose();}
  });
});
