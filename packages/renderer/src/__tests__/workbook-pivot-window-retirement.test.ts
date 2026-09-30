import {expect, it, vi} from "vitest";
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookCellReadModels, getWorkbookPivotFieldHeaderReadModels} from "@msheet/session/runtime";
import {buildWorkbookCanvasCells} from "../workbook-canvas-cell-source";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {createWorkbookGridWindowInput} from "../workbook-grid-window";
const sourceReads = vi.hoisted(() => vi.fn());
vi.mock("../../../workbook-runtime/src/features/pivot-source", async importOriginal => {
  const actual = await importOriginal<typeof import("../../../workbook-runtime/src/features/pivot-source")>();
  return {...actual, preparePivotSource: (...args: Parameters<typeof actual.preparePivotSource>) => {sourceReads(); return actual.preparePivotSource(...args);}};
});

it("reads original overlapping Pivot windows and clips frozen-pane overscan", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    await session.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30");
    session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    const insertion = createWorkbookPivotInsertion(session), model = insertion.read();
    try {
      if (!model.enabled) throw Error("Expected source");
      expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});
    } finally {insertion.dispose();}
    const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
    const windows = [{rowStart: 1, rowEnd: 1, colStart: 1, colEnd: 2}, {rowStart: 1, rowEnd: 1, colStart: 2, colEnd: 2}];
    expect(sourceReads).toHaveBeenCalled();
    sourceReads.mockClear();
    for (const window of windows) {
      const range = {start: {row: 1, col: window.colStart}, end: {row: 1, col: 2}};
      const expected = window.colStart === 1 ? [{row: 1, col: 1}, {row: 1, col: 2}] : [{row: 1, col: 2}];
      expect(getWorkbookCellReadModels(snapshot, {topLeft: range.start, bottomRight: range.end}).map(cell => cell.coord)).toEqual(expected);
      const cells = buildWorkbookCanvasCells(snapshot, layout, window);
      expect(cells.map(cell => cell.bounds.topLeft)).toEqual(expected);
      expect(cells.map(cell => cell.displayValue)).toEqual(window.colStart === 1 ? ["2", "20"] : ["20"]);
      expect(getWorkbookPivotFieldHeaderReadModels(snapshot, range)).toEqual([]);
    }
    expect(snapshot.workbook.pivotReports()[0].range).toEqual({start: {row: 0, col: 0}, end: {row: 3, col: 2}});
    expect(sourceReads).not.toHaveBeenCalled();
    expect(await session.execute({kind: "sheet.setFreeze", sheetId: snapshot.activeSheetId, rows: 1, cols: 2})).toMatchObject({status: "committed"});
    const frozen = session.snapshot(); sourceReads.mockClear();
    const output = createWorkbookGridFrame(frozen, {width: 600, height: 300, scrollLeft: 0, scrollTop: 0});
    const body = output.frame.cellPanes.find(entry => entry.pane.id === "body")!;
    const frozenColumns = output.frame.cellPanes.find(entry => entry.pane.id === "frozen-columns")!;
    const b2 = (cells: typeof body.cells) => cells.find(cell => cell.bounds.topLeft.row === 1 && cell.bounds.topLeft.col === 1)!;
    const c2 = body.cells.find(cell => cell.bounds.topLeft.row === 1 && cell.bounds.topLeft.col === 2)!;
    // The body intentionally carries B2 as overscan. Its right edge is the
    // body's clip start, so no part is visible there; the frozen pane owns B2.
    expect(b2(body.cells).displayValue).toBe("2");
    expect(b2(body.cells).rect).toEqual({left: 100, top: 24, width: 100, height: 24});
    expect(body.pane.sheetViewport.left).toBe(200);
    expect(b2(body.cells).rect.left + b2(body.cells).rect.width).toBe(body.pane.sheetViewport.left);
    expect(b2(frozenColumns.cells).rect).toEqual(b2(body.cells).rect);
    expect(frozenColumns.pane.sheetViewport).toMatchObject({left: 0, top: 24, width: 200});
    expect(frozenColumns.cells.filter(cell => cell.bounds.topLeft.row === 1 && cell.bounds.topLeft.col === 1)).toHaveLength(1);
    expect(frozenColumns.cells.some(cell => cell.bounds.topLeft.col === 2)).toBe(false);
    expect(c2.displayValue).toBe("20");
    expect(c2.rect).toEqual({left: 200, top: 24, width: 100, height: 24});
    expect(body.cells.filter(cell => cell.bounds.topLeft.row === 1 && cell.bounds.topLeft.col === 2)).toHaveLength(1);
    expect(frozenColumns.pane.viewportRect.left + frozenColumns.pane.viewportRect.width).toBe(body.pane.viewportRect.left);
    expect(output.pivotOutline.every(piece => piece.rect.width === 300 && piece.rect.height === 96)).toBe(true);
    expect(output.pivotOutline.length).toBeGreaterThan(0);
    expect(sourceReads).not.toHaveBeenCalled();
    expect(session.snapshot().workbook).toBe(frozen.workbook);
    expect(session.snapshot().history).toEqual(frozen.history);
  } finally {session.dispose();}
});
