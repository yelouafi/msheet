import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {createGridViewportCanvasModel, createGridViewportCanvasSurfaceController} from "../grid-viewport-canvas";
import {CanvasRasterFake} from "./canvas-raster-fake";

async function selectedAxisFixture() {
  const seed = createWorkbookSession({rows: 10, cols: 6}, () => {});
  const document = seed.snapshot().workbook.document();
  seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets, "sheet-1": {...document.sheets["sheet-1"],
    columnFormats: [
      {start: 2, end: 2, format: {bgColor: "#ffff00"}},
      {start: 3, end: 3, format: {bgColor: "#ffffff"}},
    ],
  }}}, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  await session.selectCell("sheet-1", {row: 1, col: 1});
  await session.selectCell("sheet-1", {row: 5, col: 3}, true);
  return session;
}

function selectionFrame(session: ReturnType<typeof createWorkbookSession>, scrollLeft = 0, scrollTop = 0) {
  return createWorkbookGridFrame(session.snapshot(),
    {width: 650, height: 192, scrollLeft, scrollTop},
    {chrome: {rowHeaderWidth: 50, columnHeaderHeight: 24}, overscan: {x: 0, y: 0}});
}

it("paints selection over the foreground cache, clears it at F1, and matches fresh selected pixels after scrolling", async () => {
  const session = await selectedAxisFixture();
  try {
    const canvas = new CanvasRasterFake();
    const caches = [new CanvasRasterFake(), new CanvasRasterFake()];
    const availableCaches = [...caches];
    const controller = createGridViewportCanvasSurfaceController({canvas,
      createCacheCanvas: () => availableCaches.shift()!});
    const paint = (frame: ReturnType<typeof selectionFrame>) => controller.paint({
      model: createGridViewportCanvasModel({frameModel: frame.frame, foregroundCacheKey: frame.foregroundCacheKey}),
      paintCacheKey: "font",
    });
    const first = selectionFrame(session);
    paint(first);
    expect(canvas.pixels).toHaveLength(124800);
    expect(canvas.pixels[84 * 650 + 300]).toBe("#e8f000"); // C3
    expect(caches).toHaveLength(2);
    expect(caches[0].pixels).toHaveLength(124800);
    expect(caches[0].pixels[84 * 650 + 300]).toBe("#ffff00");

    await session.selectCell("sheet-1", {row: 0, col: 5});
    const unselected = selectionFrame(session);
    expect(unselected.foregroundCacheKey).toBe(first.foregroundCacheKey);
    paint(unselected);
    expect(canvas.pixels[84 * 650 + 300]).toBe("#ffff00");

    session.select("sheet-1", {activeCell: {row: 1, col: 1},
      ranges: [{start: {row: 1, col: 1}, end: {row: 5, col: 3}}]});
    paint(selectionFrame(session));
    expect(canvas.pixels[84 * 650 + 300]).toBe("#e8f000");
    const scrolled = selectionFrame(session, 20, 6);
    expect(scrolled.foregroundCacheKey).toBe(first.foregroundCacheKey);
    paint(scrolled);
    const fresh = new CanvasRasterFake();
    createGridViewportCanvasSurfaceController({canvas: fresh, createCacheCanvas: () => new CanvasRasterFake()}).paint({
      model: createGridViewportCanvasModel({frameModel: scrolled.frame, foregroundCacheKey: scrolled.foregroundCacheKey}),
      paintCacheKey: "font",
    });
    expect(canvas.pixels).toHaveLength(124800);
    expect(fresh.pixels).toHaveLength(124800);
    // B3:C3:D3 and B6:C6:D6 interiors after the 20px/6px scroll.
    const pixels = [78 * 650 + 180, 78 * 650 + 280, 78 * 650 + 380,
      150 * 650 + 180, 150 * 650 + 280, 150 * 650 + 380];
    expect(pixels).toHaveLength(6);
    expect(pixels.map(index => canvas.pixels[index])).toEqual([
      "#e8f0fe", "#e8f000", "#e8f0fe", "#e8f0fe", "#e8f000", "#e8f0fe",
    ]);
    expect(pixels.map(index => canvas.pixels[index])).toEqual(pixels.map(index => fresh.pixels[index]));
  } finally {session.dispose();}
});

it("tints both disjoint B2:B3 and D2:D3 ranges while leaving active B2 and C2:C3 unchanged", async () => {
  const session = await selectedAxisFixture();
  try {
    session.select("sheet-1", {activeCell: {row: 1, col: 1}, ranges: [
      {start: {row: 1, col: 1}, end: {row: 2, col: 1}},
      {start: {row: 1, col: 3}, end: {row: 2, col: 3}},
    ]});
    expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1}, ranges: [
      {start: {row: 1, col: 1}, end: {row: 2, col: 1}},
      {start: {row: 1, col: 3}, end: {row: 2, col: 3}},
    ]});
    const {frame, foregroundCacheKey} = selectionFrame(session);
    expect(frame.cellPanes).toHaveLength(1);
    const cells = frame.cellPanes[0].cells;
    expect(cells).toHaveLength(42);
    expect(cells.filter(cell => cell.selectionBackgroundColor).map(cell => ({
      cell: cell.bounds.topLeft, tint: cell.selectionBackgroundColor,
    }))).toEqual([
      {cell: {row: 1, col: 3}, tint: "#e8f0fe"},
      {cell: {row: 2, col: 1}, tint: "#e8f0fe"},
      {cell: {row: 2, col: 3}, tint: "#e8f0fe"},
    ]);
    expect(cells.find(cell => cell.bounds.topLeft.row === 1 && cell.bounds.topLeft.col === 3))
      .toMatchObject({backgroundColor: "#ffffff", selectionBackgroundColor: "#e8f0fe"});
    const canvas = new CanvasRasterFake();
    createGridViewportCanvasSurfaceController({canvas}).paint({
      model: createGridViewportCanvasModel({frameModel: frame, foregroundCacheKey}), paintCacheKey: "font",
    });
    expect(canvas.pixels).toHaveLength(124800);
    expect([canvas.pixels[60 * 650 + 200], canvas.pixels[84 * 650 + 200],
      canvas.pixels[60 * 650 + 400], canvas.pixels[84 * 650 + 400],
      canvas.pixels[60 * 650 + 300], canvas.pixels[84 * 650 + 300]])
      .toEqual(["#fff", "#e8f0fe", "#e8f0fe", "#e8f0fe", "#ffff00", "#ffff00"]);
  } finally {session.dispose();}
});

it("tints frozen-row C2, frozen-column B3 and body C3 but excludes corner B2 before and after scrolling", async () => {
  const session = await selectedAxisFixture();
  try {
    expect((await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 2, cols: 2})).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1")).toMatchObject({frozenRows: 2, frozenColumns: 2});
    const canvas = new CanvasRasterFake();
    const controller = createGridViewportCanvasSurfaceController({canvas, createCacheCanvas: () => new CanvasRasterFake()});
    for (const [scrollLeft, scrollTop] of [[0, 0], [20, 6]]) {
      const {frame, foregroundCacheKey} = selectionFrame(session, scrollLeft, scrollTop);
      expect(frame.cellPanes.map(({pane}) => pane.id)).toEqual(["body", "frozen-rows", "frozen-columns", "corner"]);
      const probes = frame.cellPanes.flatMap(({pane, cells}) => cells
        .filter(cell => [1, 2].includes(cell.bounds.topLeft.row) && [1, 2].includes(cell.bounds.topLeft.col))
        .map(cell => ({pane: pane.id, cell: cell.bounds.topLeft, tint: cell.selectionBackgroundColor ?? null})));
      expect(probes).toEqual([
        {pane: "body", cell: {row: 2, col: 2}, tint: "#e8f0fe"},
        {pane: "frozen-rows", cell: {row: 1, col: 2}, tint: "#e8f0fe"},
        {pane: "frozen-columns", cell: {row: 2, col: 1}, tint: "#e8f0fe"},
        {pane: "corner", cell: {row: 1, col: 1}, tint: null},
      ]);
      controller.paint({model: createGridViewportCanvasModel({frameModel: frame, foregroundCacheKey}), paintCacheKey: "font"});
      expect(canvas.pixels).toHaveLength(124800);
      expect(canvas.pixels[60 * 650 + 200]).toBe("#fff"); // B2 stays fixed and active.
      expect(canvas.pixels[60 * 650 + 300 - scrollLeft]).toBe("#e8f000"); // C2
      expect(canvas.pixels[(84 - scrollTop) * 650 + 200]).toBe("#e8f0fe"); // B3
      expect(canvas.pixels[(84 - scrollTop) * 650 + 300 - scrollLeft]).toBe("#e8f000"); // C3
    }
  } finally {session.dispose();}
});

it("multiplies a light-grey selected fill to the literal interior pixel #dce4f1", async () => {
  const session = await selectedAxisFixture();
  try {
    expect((await session.execute({kind: "cells.format", sheetId: "sheet-1",
      writes: [{row: 2, col: 1, format: {bgColor: "#f2f2f2"}}]})).status).toBe("committed");
    const {frame, foregroundCacheKey} = selectionFrame(session);
    expect(frame.cellPanes).toHaveLength(1);
    expect(frame.cellPanes[0].cells).toHaveLength(42);
    expect(frame.cellPanes[0].cells.find(cell => cell.bounds.topLeft.row === 2 && cell.bounds.topLeft.col === 1))
      .toMatchObject({backgroundColor: "#f2f2f2", selectionBackgroundColor: "#e8f0fe"});
    const canvas = new CanvasRasterFake();
    createGridViewportCanvasSurfaceController({canvas}).paint({
      model: createGridViewportCanvasModel({frameModel: frame, foregroundCacheKey}), paintCacheKey: "font",
    });
    expect(canvas.pixels).toHaveLength(124800);
    // round((232, 240, 254) * 242 / 255) = (220, 228, 241).
    expect(canvas.pixels[84 * 650 + 200]).toBe("#dce4f1");
  } finally {session.dispose();}
});

it("tints C3 and C4 under a yellow axis fill in B2:D6, excludes B2, and clears cached tint at F1", async () => {
  const session = await selectedAxisFixture();
  try {
    const first = selectionFrame(session);
    expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1},
      ranges: [{start: {row: 1, col: 1}, end: {row: 5, col: 3}}]});
    expect(first.frame.cellPanes).toHaveLength(1);
    const cells = first.frame.cellPanes[0].cells;
    expect(cells).toHaveLength(42);
    expect(cells.filter(cell => cell.selectionBackgroundColor)).toHaveLength(14);
    expect(cells.filter(cell => cell.bounds.topLeft.col === 2 && [2, 3].includes(cell.bounds.topLeft.row)))
      .toMatchObject([
        {backgroundColor: "#ffff00", selectionBackgroundColor: "#e8f0fe"},
        {backgroundColor: "#ffff00", selectionBackgroundColor: "#e8f0fe"},
      ]);
    expect(cells.find(cell => cell.bounds.topLeft.row === 1 && cell.bounds.topLeft.col === 1))
      .not.toHaveProperty("selectionBackgroundColor");
    await session.selectCell("sheet-1", {row: 0, col: 5});
    const next = selectionFrame(session);
    expect(next.foregroundCacheKey).toBe(first.foregroundCacheKey);
    expect(next.frame.cellPanes).toHaveLength(1);
    expect(next.frame.cellPanes[0].cells).toHaveLength(42);
    expect(next.frame.cellPanes[0].cells[0]).toBe(cells[0]);
    expect(next.frame.cellPanes[0].cells.filter(cell => cell.selectionBackgroundColor)).toHaveLength(0);
    expect(next.frame.cellPanes[0].cells.find(cell => cell.bounds.topLeft.row === 2 && cell.bounds.topLeft.col === 2))
      .toMatchObject({backgroundColor: "#ffff00"});
    // Previously published frames retain their selection decoration.
    expect(cells.filter(cell => cell.selectionBackgroundColor)).toHaveLength(14);
  } finally {session.dispose();}
});

it("tints explicit and conditional fills while preserving text and data bar pixels", async () => {
  const session = await selectedAxisFixture();
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 3, col: 1, input: "Text"}, {row: 4, col: 1, input: "42"}]},
      {kind: "cells.format", sheetId: "sheet-1", writes: [{row: 3, col: 1, format: {bgColor: "#ffff00"}}]},
      {kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
        ranges: [{start: {row: 4, col: 1}, end: {row: 4, col: 1}}],
        condition: {type: "formula", formula: "=TRUE"}, format: {bgColor: "#ffffff"},
      }},
      {kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
        ranges: [{start: {row: 4, col: 1}, end: {row: 4, col: 1}}],
        condition: {type: "dataBar", color: "#ff0000", showValue: false}, format: {},
      }},
    ]})).status).toBe("committed");
    const {frame, foregroundCacheKey} = selectionFrame(session);
    expect(frame.cellPanes).toHaveLength(1);
    expect(frame.cellPanes[0].cells).toHaveLength(42);
    const filled = frame.cellPanes[0].cells.filter(cell => cell.bounds.topLeft.col === 1 && [3, 4].includes(cell.bounds.topLeft.row));
    expect(filled).toHaveLength(2);
    expect(filled).toMatchObject([
      {backgroundColor: "#ffff00", displayValue: "Text", selectionBackgroundColor: "#e8f0fe"},
      {backgroundColor: "#ffffff", dataBar: {color: "#ff0000"}, selectionBackgroundColor: "#e8f0fe"},
    ]);
    const canvas = new CanvasRasterFake();
    createGridViewportCanvasSurfaceController({canvas}).paint({
      model: createGridViewportCanvasModel({frameModel: frame, foregroundCacheKey}), paintCacheKey: "font",
    });
    expect(canvas.pixels).toHaveLength(124800);
    expect(canvas.pixels[108 * 650 + 160]).toBe("#000000");
    expect(canvas.pixels[108 * 650 + 220]).toBe("#e8f000");
    expect(canvas.pixels[132 * 650 + 160]).toBe("#e80000");
  } finally {session.dispose();}
});

it("multiplies selection over yellow and white axis fills with the same white and unfilled interior pixel", async () => {
  const session = await selectedAxisFixture();
  try {
    const {frame, foregroundCacheKey} = selectionFrame(session);
    const canvas = new CanvasRasterFake();
    const controller = createGridViewportCanvasSurfaceController({canvas});
    controller.paint({model: createGridViewportCanvasModel({frameModel: frame, foregroundCacheKey}), paintCacheKey: "font"});
    expect(canvas.pixels).toHaveLength(124800);
    // B3, C3, D3 interiors: columns 100px, rows 24px, chrome 50/24px.
    expect(canvas.pixels[84 * 650 + 300]).toBe("#e8f000");
    expect(canvas.pixels[84 * 650 + 200]).toBe("#e8f0fe");
    expect(canvas.pixels[84 * 650 + 400]).toBe("#e8f0fe");
    expect(canvas.pixels[84 * 650 + 400]).toBe(canvas.pixels[84 * 650 + 200]);
    expect(canvas.pixels[60 * 650 + 200]).toBe("#fff");
  } finally {session.dispose();}
});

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
