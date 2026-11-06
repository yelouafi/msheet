import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {createGridViewportCanvasModel, createGridViewportCanvasSurfaceController} from "../grid-viewport-canvas";
import {CanvasRasterFake} from "./canvas-raster-fake";

it("covers interior gridline pixels in a white empty column and retains them in an unstyled column", async () => {
  const seed = createWorkbookSession({rows: 10, cols: 26}, () => {}), document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets, "sheet-1": {...document.sheets["sheet-1"],
    columnFormats: [{start: 1, end: 16383, format: {bgColor: "#ffffff"}}],
  }}}, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    await session.selectCell("sheet-1", {row: 9, col: 25});
    const {frame, foregroundCacheKey} = createWorkbookGridFrame(session.snapshot(),
      {width: 350, height: 120, scrollLeft: 0, scrollTop: 0},
      {chrome: {rowHeaderWidth: 50, columnHeaderHeight: 24}, overscan: {x: 0, y: 0}});
    const canvas = new CanvasRasterFake(), overlayCanvas = new CanvasRasterFake();
    const controller = createGridViewportCanvasSurfaceController({canvas, overlayCanvas});
    controller.paint({model: createGridViewportCanvasModel({frameModel: frame, foregroundCacheKey}), paintCacheKey: "font"});
    expect(canvas.pixels).toHaveLength(42000);
    // Default columns are 100px, rows 24px; chrome offsets are 50/24px.
    // B2's lower boundary is y=72; A2 retains that horizontal gridline.
    expect(canvas.pixels[72 * 350 + 200]).toBe("#ffffff");
    expect(canvas.pixels[72 * 350 + 100]).toBe("#e5e7eb");
    const interior = Array.from({length: 90}, (_, dx) => canvas.pixels[72 * 350 + 155 + dx]);
    expect(interior).toHaveLength(90);
    expect(new Set(interior)).toEqual(new Set(["#ffffff"]));
  } finally {session.dispose();}
});
