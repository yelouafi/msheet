import {expect, it} from "vitest";
import {createWorkbookSession, type WorkbookSession} from "../workbook-session";
import {getWorkbookToolbarFillReadModel} from "../workbook-toolbar-fill";

// Excel reference: the Series dialog (DataSeries) in Excel 16.114 for Mac, probed 2026-10-22. With "Series in" left
// at its default, 3x5 and 3x3 selections fill by rows, 6x1 by columns and 1x6 by rows; 5x3 was not probed and
// follows the same rule (by rows unless taller than wide). The default step is 1 without Trend, and a date first
// cell defaults to a Date series stepping by day.
const id = "sheet-1";
const select = (session: WorkbookSession, top: number, left: number, bottom: number, right: number) =>
  session.select(id, {activeCell: {row: top, col: left}, ranges: [{start: {row: top, col: left}, end: {row: bottom, col: right}}]});
const input = (session: WorkbookSession, row: number, col: number) => session.snapshot().workbook.cell(id, {row, col})?.input ?? "";

it.each([
  {shape: "3x5", bottom: 3, right: 5, direction: "right"},
  {shape: "3x3", bottom: 3, right: 3, direction: "right"},
  {shape: "1x6", bottom: 1, right: 6, direction: "right"},
  {shape: "6x1", bottom: 6, right: 1, direction: "down"},
  {shape: "5x3 (unprobed, by the rule)", bottom: 5, right: 3, direction: "down"},
] as const)("defaults a $shape selection to fill $direction", async ({bottom, right, direction}) => {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {});
  try {
    session.selectCell(id, {row: 1, col: 1});
    await session.pasteText("1");
    select(session, 1, 1, bottom, right);
    const series = getWorkbookToolbarFillReadModel(session.snapshot()).series;
    expect(series).toMatchObject({enabled: true, defaultDirection: direction, step: 1});
    expect(series.command.options).toEqual({kind: "series", direction, seriesType: "number", step: 1});
  } finally {session.dispose();}
});

it("fills a 3x5 selection by rows from each row's first cell with step 1, as Excel does", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    session.selectCell(id, {row: 1, col: 1});
    await session.pasteText("1\t3\n10\n100");
    select(session, 1, 1, 3, 5);
    const series = getWorkbookToolbarFillReadModel(session.snapshot()).series;
    expect((await session.execute(series.command)).status).toBe("committed");
    expect([1, 2, 3, 4, 5].map(col => input(session, 1, col))).toEqual(["1", "2", "3", "4", "5"]);
    expect([1, 2, 3, 4, 5].map(col => input(session, 2, col))).toEqual(["10", "11", "12", "13", "14"]);
    expect([1, 2, 3, 4, 5].map(col => input(session, 3, col))).toEqual(["100", "101", "102", "103", "104"]);
  } finally {session.dispose();}
});

it("keeps step 1 when two numbers are selected: no step inference without Trend", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    await session.pasteText("1\n3");
    select(session, 0, 0, 5, 0);
    const series = getWorkbookToolbarFillReadModel(session.snapshot()).series;
    expect(series).toMatchObject({step: 1, defaultDirection: "down", defaultSeriesType: "number"});
    expect((await session.execute(series.command)).status).toBe("committed");
    expect([0, 1, 2, 3, 4, 5].map(row => input(session, row, 0))).toEqual(["1", "2", "3", "4", "5", "6"]);
  } finally {session.dispose();}
});

it("defaults a date first cell to a Date series stepping by day", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    await session.pasteText("2026-01-31");
    select(session, 0, 0, 2, 0);
    const series = getWorkbookToolbarFillReadModel(session.snapshot()).series;
    expect(series).toMatchObject({step: 1, defaultSeriesType: "date"});
    expect((await session.execute(series.command)).status).toBe("committed");
    expect([0, 1, 2].map(row => input(session, row, 0))).toEqual(["1/31/2026", "2/1/2026", "2/2/2026"]);
  } finally {session.dispose();}
});
