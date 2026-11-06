import {expect, it} from "vitest";
import {createWorkbookSession, getWorkbookPrintReadModel} from "@msheet/session";
import {createSpreadsheetPrintPreviewViewModel} from "../print-preview-view-model";
import {buildWorkbookCanvasCells} from "../workbook-canvas-cell-source";
import {createWorkbookGridWindowInput} from "../workbook-grid-window";
import {createCenterAcrossSelectionRunResolver} from "../center-across-selection";

const sheetId = "sheet-1";
const settings = {orientation: "portrait", paperSize: {kind: "preset", id: "a4"},
  margins: {kind: "custom", topMm: 0, leftMm: 0, bottomMm: 0, rightMm: 0},
  scaling: {kind: "actual"}, printGridlines: true, printHeadings: false} as const;
const preview = (session: ReturnType<typeof createWorkbookSession>) => createSpreadsheetPrintPreviewViewModel(
  getWorkbookPrintReadModel(session.snapshot()), {measureTextWidthPx: (text, font) => text.length * font.sizePt});
const rounded = (n: number) => Number(n.toFixed(6));
async function formatRun(session: ReturnType<typeof createWorkbookSession>, row = 0, start = 0, end = 4) {
  expect((await session.execute({kind: "cells.format", sheetId, writes: Array.from({length: end - start + 1}, (_, index) =>
    ({row, col: start + index, format: {align: "centerAcrossSelection" as const}}))})).status).toBe("committed");
}

it("print and canvas agree on owner/end columns for Excel plan rows 1–11", async () => {
  const session = createWorkbookSession({rows: 12, cols: 6}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Title"}, {row: 1, col: 1, input: "Title"},
      {row: 2, col: 0, input: "Title"}, {row: 2, col: 3, input: "x"},
      {row: 3, col: 0, input: "Title"}, {row: 4, col: 0, input: "'1234567890123456789012345678901234567890"},
      {row: 5, col: 0, input: "42"}, {row: 6, col: 0, input: "Over fills"},
      {row: 7, col: 1, input: "Title"}, {row: 8, col: 1, input: "Alone"},
      {row: 9, col: 0, input: "Title"}, {row: 9, col: 2, input: '=""'}, {row: 10, col: 2, input: "Title"},
    ]})).status).toBe("committed");
    for (const [row, end] of [4, 4, 4, 2, 1, 2, 2, 2, 1, 4, 4].entries()) await formatRun(session, row, 0, end);
    expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings})).status).toBe("committed");
    const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
    const canvas = buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 10, colStart: 0, colEnd: 5});
    expect(canvas).toHaveLength(66);
    const canvasRuns = canvas.filter(cell => cell.displayValue).map(cell => [cell.bounds.topLeft.row, cell.bounds.topLeft.col,
      Math.round((cell.textLayoutRect!.left + cell.textLayoutRect!.width) / 100) - 1]);
    const pages = preview(session).pages;
    expect(pages).toHaveLength(1);
    const printRuns = pages[0].texts.map(text => [text.row, text.col,
      Math.round((text.textBoxLeftMm + text.textBoxWidthMm) / (25.4 * 100 / 96)) - 1]);
    const expected = [[0, 0, 4], [1, 1, 4], [2, 0, 2], [2, 3, 4], [3, 0, 2], [4, 0, 1],
      [5, 0, 2], [6, 0, 2], [7, 1, 2], [8, 1, 1], [9, 0, 1], [10, 2, 4]];
    expect(canvasRuns).toEqual(expected);
    expect(printRuns).toEqual(expected);
  } finally {session.dispose();}
});

it.each([{start: 0, end: 3, left: 0}, {start: 2, end: 7, left: -52.916667}])(
  "canvas and print retain the A:H run when the area is $start:$end", async ({start, end, left}) => {
    const session = createWorkbookSession({rows: 1, cols: 8}, error => {throw error;});
    try {
      await formatRun(session, 0, 0, 7);
      expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "TITLE"}]})).status).toBe("committed");
      expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {...settings,
        printArea: [{start: {row: 0, col: start}, end: {row: 0, col: end}}]}})).status).toBe("committed");
      const snapshot = session.snapshot(), {layout} = createWorkbookGridWindowInput(snapshot);
      const cells = buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 0, colStart: start, colEnd: end});
      expect(cells).toHaveLength(start === 0 ? 4 : 7);
      const owners = cells.filter(cell => cell.centerAcrossRun);
      expect(owners).toHaveLength(1);
      expect(owners[0]).toMatchObject({bounds: {topLeft: {row: 0, col: 0}}, textLayoutRect: {left: 0, width: 800}});
      const pages = preview(session).pages;
      expect(pages).toHaveLength(1);
      expect(pages[0].texts.map(text => [text.col, rounded(text.textBoxLeftMm), rounded(text.textBoxWidthMm)]))
        .toEqual([[0, left, 211.666667]]);
    } finally {session.dispose();}
  });

it("CF left on a follower ends the print run and CF left on its owner removes the run", async () => {
  const session = createWorkbookSession({rows: 2, cols: 6}, error => {throw error;});
  try {
    await formatRun(session);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Title"}]})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings})).status).toBe("committed");
    const box = () => {
      const pages = preview(session).pages;
      expect(pages).toHaveLength(1);
      expect(pages[0].texts).toHaveLength(1);
      return pages[0].texts.map(text => [text.paintTextAlign, rounded(text.textBoxWidthMm)]);
    };
    expect(box()).toEqual([["center", 132.291667]]);
    for (const col of [2, 0]) {
      expect((await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
        ranges: [{start: {row: 0, col}, end: {row: 0, col}}], condition: {type: "formula", formula: "=TRUE"}, format: {align: "left"},
      }})).status).toBe("committed");
      expect(box()).toEqual(col === 2 ? [["center", 52.916667]] : [["left", 26.458333]]);
    }
    const cells = getWorkbookPrintReadModel(session.snapshot()).sheets[0].cells;
    expect(cells).toHaveLength(5);
    expect(cells.map(cell => [cell.col, cell.centerAcrossSelection ?? false])).toEqual([[0, false], [1, true], [2, false], [3, true], [4, true]]);
  } finally {session.dispose();}
});

it("a generated spill into a follower ends the print run and shrinking restores it", async () => {
  const session = createWorkbookSession({rows: 3, cols: 6}, error => {throw error;});
  try {
    await formatRun(session, 1);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "Title"}]})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings})).status).toBe("committed");
    const width = () => {
      const pages = preview(session).pages;
      expect(pages).toHaveLength(1);
      const titles = pages[0].texts.filter(text => text.row === 1 && text.col === 0);
      expect(titles).toHaveLength(1);
      return rounded(titles[0].textBoxWidthMm);
    };
    expect(width()).toBe(132.291667);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "={1,2;3,4}"}]})).status).toBe("committed");
    expect(width()).toBe(26.458333);
    expect(getWorkbookPrintReadModel(session.snapshot()).sheets[0].cells.filter(cell => cell.row === 1).map(cell => [cell.col, cell.hasContent]))
      .toEqual([[0, true], [1, true], [2, true], [3, false], [4, false]]);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "={1,2}"}]})).status).toBe("committed");
    expect(width()).toBe(132.291667);
  } finally {session.dispose();}
});

it.each([{owner: 0, end: 4, areaStart: 3, areaEnd: 5, boxLeft: -79.375, boxWidth: 132.291667},
  {owner: 6, end: 8, areaStart: 3, areaEnd: 4, boxLeft: 79.375, boxWidth: 79.375}])(
  "finds followers of outside owner $owner through the bounded context lookup", async ({owner, end, areaStart, areaEnd, boxLeft, boxWidth}) => {
    const session = createWorkbookSession({rows: 1, cols: 10}, error => {throw error;});
    try {
      await formatRun(session, 0, owner, end);
      expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: owner, input: "x".repeat(100)}]})).status).toBe("committed");
      expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {...settings,
        printArea: [{start: {row: 0, col: areaStart}, end: {row: 0, col: areaEnd}}]}})).status).toBe("committed");
      const pages = preview(session).pages;
      expect(pages).toHaveLength(1);
      expect(pages[0].texts.map(text => [text.col, rounded(text.textBoxLeftMm), rounded(text.textBoxWidthMm)]))
        .toEqual([[owner, boxLeft, boxWidth]]);
    } finally {session.dispose();}
  });

it('an ="" owner restores gridlines while its followers still block outside G text', async () => {
  const session = createWorkbookSession({rows: 1, cols: 7}, error => {throw error;});
  try {
    await formatRun(session);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: '=""'}, {row: 0, col: 6, input: "x".repeat(100)}]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 6, format: {align: "right"}}]})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings})).status).toBe("committed");
    const sheet = getWorkbookPrintReadModel(session.snapshot()).sheets[0];
    expect(sheet.cells).toHaveLength(6);
    expect(sheet.cells[0]).toMatchObject({hasContent: true, text: "", centerAcrossSelection: true});
    const pages = preview(session).pages;
    expect(pages).toHaveLength(1);
    expect(pages[0].texts.map(text => [text.col, rounded(text.clipLeftMm), rounded(text.clipWidthMm)])).toEqual([[6, 132.291667, 52.916667]]);
    expect(pages[0].gridlines.vertical.map(line => rounded(line.leftMm))).toEqual([0, 26.458333, 52.916667, 79.375, 105.833333, 132.291667, 185.208333]);
  } finally {session.dispose();}
});

it("keeps the owner-relative 256-column run beyond a hidden margin without painting A1", async () => {
  const session = createWorkbookSession({rows: 1, cols: 260}, error => {throw error;});
  try {
    await formatRun(session, 0, 2, 257);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "x".repeat(25)}]})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes:
      [1, ...Array.from({length: 253}, (_, i) => i + 3)].map(index => ({index, hidden: true}))})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {...settings,
      printArea: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]}})).status).toBe("committed");
    const snapshot = session.snapshot(), read = getWorkbookPrintReadModel(snapshot);
    expect(read.sheets).toHaveLength(1);
    expect(read.sheets[0].cells).toEqual([]);
    expect(read.sheets[0].contextCells.map(cell => cell.col)).toEqual([2, 256, 257]);
    const {layout} = createWorkbookGridWindowInput(snapshot);
    const owners = buildWorkbookCanvasCells(snapshot, layout, {rowStart: 0, rowEnd: 0, colStart: 0, colEnd: 259})
      .filter(cell => cell.centerAcrossRun);
    expect(owners).toHaveLength(1);
    expect(owners[0].textLayoutRect).toMatchObject({left: 100, width: 300});
    const byCol = new Map(read.sheets[0].contextCells.map(cell => [cell.col, cell]));
    const boundaries = [0];
    for (let col = 0; col < 260; col++) boundaries.push(boundaries[col] + (col === 1 || col >= 3 && col <= 255 ? 0 : 26.458333333333332));
    const resolver = createCenterAcrossSelectionRunResolver({columnBoundaries: boundaries, readCell: (_row, col) => ({
      centerAcrossSelection: byCol.get(col)?.centerAcrossSelection === true,
      hasContent: byCol.get(col)?.hasContent ?? false, isMerged: false,
    })});
    expect(resolver.resolveRow(0, 0, 259).map(run => [run.ownerCol, run.endCol, rounded(run.width)]))
      .toEqual([[2, 257, 79.375]]);
    const pages = createSpreadsheetPrintPreviewViewModel(read, {measureTextWidthPx: (text, font) => text.length * font.sizePt}).pages;
    expect(pages).toHaveLength(1);
    expect(pages[0].texts).toEqual([]);
  } finally {session.dispose();}
});

it("workbook print keeps the inactive sheet's A:I follower context and title placement", async () => {
  const session = createWorkbookSession({rows: 1, cols: 9}, error => {throw error;});
  try {
    await formatRun(session, 0, 0, 8);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "TITLE"}]})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.setPrintSettings", sheetId, settings: {...settings,
      printArea: [{start: {row: 0, col: 3}, end: {row: 0, col: 4}}]}})).status).toBe("committed");
    await session.createSheet("Active sheet");
    expect(session.snapshot().activeSheetId).not.toBe(sheetId);
    expect(session.setPrintScope("workbook")).toBe(true);
    const read = getWorkbookPrintReadModel(session.snapshot());
    expect(read.sheets).toHaveLength(2);
    expect(read.sheets[0].contextCells.map(cell => [cell.col, cell.centerAcrossSelection])).toEqual([
      [0, true], [1, true], [2, true], [5, true], [6, true], [7, true], [8, true],
    ]);
    const pages = preview(session).pages;
    expect(pages).toHaveLength(2);
    expect(pages[0].texts.map(text => [text.text, rounded(text.textBoxLeftMm), rounded(text.textBoxWidthMm)]))
      .toEqual([["TITLE", -79.375, 238.125]]);
    expect(pages[1].texts).toEqual([]);
  } finally {session.dispose();}
});
