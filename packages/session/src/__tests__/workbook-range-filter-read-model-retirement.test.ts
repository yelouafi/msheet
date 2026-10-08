import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, getWorkbookRangeFilterHeadersReadModel, getWorkbookFilterMenuReadModel, getWorkbookFilterColorsReadModel} from "../runtime";
it("serves the original worksheet filter labels, counts, types and effective colors", async () => {
  const s = createWorkbookSession({}, error => {throw error;});
  try {
    const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 3, col: 1}};
    await s.pasteText("Status\tAmount\nOpen\t30\nClosed\t10\nOpen\t20");
    await s.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {bgColor: "#34A853"}}]});
    await s.execute({kind: "filter.set", target: {kind: "range", sheetId}, range, criteria: {0: {type: "equals", value: "Open"}}});
    const before = s.snapshot(), listener = vi.fn(), off = s.subscribe(listener);
    const headers = getWorkbookRangeFilterHeadersReadModel(before);
    expect(before.workbook.sheet(sheetId).filters.default.range).toEqual(range);
    expect(headers.map(header => ({col: header.cell.col, label: header.label, filtered: header.filtered, sorted: !!header.sort}))).toEqual([
      {col: 0, label: "Status", filtered: true, sorted: false}, {col: 1, label: "Amount", filtered: false, sorted: false},
    ]);
    const model = getWorkbookFilterMenuReadModel(before, headers[0].target);
    if (model.status !== "available") throw Error("Expected menu");
    expect(model.header.target).toEqual({kind: "range", sheetId, filterId: "default", col: 0});
    expect(model.header.criterion).toEqual({type: "equals", value: "Open"});
    expect(model.columnValueType).toBe("text");
    expect(model.options.map(({label, count, criterion, selected}) => ({label, count, criterion, selected}))).toEqual([
      {label: "Closed", count: 1, criterion: {type: "equals", value: "Closed"}, selected: false},
      {label: "Open", count: 2, criterion: {type: "equals", value: "Open"}, selected: true},
    ]);
    const colors = getWorkbookFilterColorsReadModel(before, headers[0].target);
    if (colors.status !== "available") throw Error("Expected colors");
    expect(colors.options.filter(option => option.color !== null).map(({target, color}) => ({target, color})))
      .toEqual([{target: "bgColor", color: "#34a853"}]);
    expect(colors.options.find(option => option.target === "bgColor" && option.color === null)?.count).toBe(2);
    expect(getWorkbookFilterMenuReadModel(before, headers[1].target)).toMatchObject({status: "available", columnValueType: "number"});
    expect(listener).not.toHaveBeenCalled(); expect(s.snapshot()).toBe(before); off();
    await s.execute({kind: "filter.set", target: {kind: "range", sheetId}, range: {...range, end: {row: 4, col: 1}}, criteria: {}});
    const expanded = getWorkbookFilterMenuReadModel(s.snapshot(), headers[0].target);
    expect(expanded).toMatchObject({status: "available", options: [
      {label: "Closed", count: 1}, {label: "Open", count: 2}, {label: "", count: 1, criterion: {type: "blank"}, selected: true},
    ]});
    expect(getWorkbookFilterMenuReadModel(before, headers[0].target)).toEqual(model);
  } finally {s.dispose();}
});
