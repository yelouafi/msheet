import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {createGridViewportCanvasModel, createGridViewportCanvasSurfaceController} from "../grid-viewport-canvas";
import {CanvasRasterFake} from "./canvas-raster-fake";

const sheetId = "sheet-1";
function surface(cached = true) {
  const canvas = new CanvasRasterFake(), overlayCanvas = new CanvasRasterFake();
  const controller = createGridViewportCanvasSurfaceController({canvas,
    ...(cached ? {overlayCanvas} : {createCacheCanvas: () => new CanvasRasterFake()})});
  return {canvas, controller};
}
function model(session: ReturnType<typeof createWorkbookSession>, scrollLeft = 10, overscan = 0) {
  const {frame, foregroundCacheKey} = createWorkbookGridFrame(session.snapshot(),
    {width: 350, height: 72, scrollLeft, scrollTop: 1},
    {chrome: {rowHeaderWidth: 50, columnHeaderHeight: 24}, overscan: {x: overscan, y: 0}});
  return createGridViewportCanvasModel({frameModel: frame, foregroundCacheKey});
}
function expectFullPixels(actual: CanvasRasterFake, next: ReturnType<typeof model>, cached = true, label = "") {
  const fresh = surface(cached);
  fresh.controller.paint({model: next, paintCacheKey: "font"});
  expect(actual.pixels).toHaveLength(25200);
  const different = actual.pixels.flatMap((color, index) => color === fresh.canvas.pixels[index] ? [] : [index]);
  expect(different.length, `${label}: first different pixels ${different.slice(0, 5)}`).toBe(0);
}
async function setup(session: ReturnType<typeof createWorkbookSession>, wrap = false, wide = false) {
  expect((await session.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: wide ? "A very wide heading centred across the selection and extending beyond both run edges into empty neighbours on the same worksheet row" : "A heading centred across the entire selection"}]},
    {kind: "cells.format", sheetId, writes: Array.from({length: 5}, (_, col) => ({row: 0, col,
      format: {align: "centerAcrossSelection" as const, ...(wrap ? {wrapStyle: "wrap" as const} : {})}}))},
  ]})).status).toBe("committed");
  await session.selectCell(sheetId, {row: 1, col: 8});
}

it.each([false, true])("redraws the run owner over a follower's background and matches a full raster (wrap=%s)", async wrap => {
  const session = createWorkbookSession({rows: 2, cols: 12}, error => {throw error;});
  try {
    await setup(session, wrap);
    const first = model(session), target = surface();
    expect(first.frameModel.cellPanes).toHaveLength(1);
    expect(first.frameModel.cellPanes[0].cells).toHaveLength(8);
    target.controller.paint({model: first, paintCacheKey: "font"});
    for (const color of ["#ffff00", "#00ff00"]) {
      const next = {...first, frameModel: {...first.frameModel, cellPanes: first.frameModel.cellPanes.map(pane => ({...pane,
        cells: pane.cells.map(cell => cell.bounds.topLeft.row === 0 && cell.bounds.topLeft.col === 2 ? {...cell, backgroundColor: color} : cell),
      }))}};
      target.controller.paint({model: next, paintCacheKey: "font"});
      expectFullPixels(target.canvas, next);
      expect(target.canvas.pixels[35 * 350 + 250]).toBe("#000000");
    }
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "x"}]})).status).toBe("committed");
    const edited = model(session);
    expect(edited.frameModel.cellPanes[0].cells[0]).toMatchObject({textLayoutRect: {width: 200}});
    target.controller.paint({model: edited, paintCacheKey: "font"});
    expectFullPixels(target.canvas, edited);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: ""}]})).status).toBe("committed");
    const cleared = model(session);
    expect(cleared.frameModel.cellPanes).toHaveLength(1);
    expect(cleared.frameModel.cellPanes[0].cells).toHaveLength(8);
    const owners = cleared.frameModel.cellPanes[0].cells.filter(cell => cell.displayValue !== "");
    expect(owners).toHaveLength(1);
    expect(owners[0]).toMatchObject({textLayoutRect: {left: 0, width: 500}, centerAcrossRun: {left: 0, width: 500}});
    target.controller.paint({model: cleared, paintCacheKey: "font"});
    expectFullPixels(target.canvas, cleared);
    expect(target.canvas.pixels[35 * 350 + 250]).toBe("#000000");
  } finally {session.dispose();}
});

it.each([0, 240])("matches full raster as the owner crosses window/overscan edges (%s px)", async overscan => {
  const session = createWorkbookSession({rows: 2, cols: 12}, error => {throw error;});
  try {
    await setup(session, false, true);
    for (const cached of [true, false]) {
      const target = surface(cached);
      for (const scroll of [10, 110, 250, 350, 450, 510, 450, 350, 110, 10]) {
        const next = model(session, scroll, overscan);
        expect(next.frameModel.cellPanes).toHaveLength(1);
        expect(next.frameModel.cellPanes[0].cells.filter(cell => cell.displayValue !== "")).toHaveLength(overscan === 0 && scroll === 510 ? 0 : 1);
        target.controller.paint({model: next, paintCacheKey: "font"});
        expectFullPixels(target.canvas, next, cached, `scroll=${scroll}, overscan=${overscan}, cached=${cached}`);
      }
    }
  } finally {session.dispose();}
});
