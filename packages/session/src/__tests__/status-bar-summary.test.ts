import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
import { summarizeStatusBarCells } from "../status-bar-summary";

it("summarizes retained replacement snapshots including calculated values and stored errors", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "10"}, {row: 1, col: 0, input: "=A1*2"},
    {row: 2, col: 0, input: "=1/0"}, {row: 3, col: 0, input: "North"},
  ]});
  const retained = session.snapshot().workbook;
  const summarize = () => summarizeStatusBarCells(retained.cells("sheet-1", {
    start: {row: 0, col: 0}, end: {row: 4, col: 0},
  }).map(({cell}) => ({value: cell.value})));
  expect(summarize()).toEqual({average: 15, countNonBlank: 4, countNumbers: 2, maximum: 20, minimum: 10, sum: 30});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "100"}]});
  expect(summarize()?.sum).toBe(30);
  session.dispose();
});

it("preserves blank, text and unambiguous numeric format semantics", () => {
  expect(summarizeStatusBarCells([{value: null}])).toBeNull();
  expect(summarizeStatusBarCells([{value: ""}, {value: false}])).toMatchObject({countNonBlank: 2, countNumbers: 0, sum: null});
  const samples = [{value: {kind: "number" as const, value: 0.25}, displayFormat: "0%"},
    {value: {kind: "number" as const, value: 0.75}, displayFormat: "0%"}];
  expect(summarizeStatusBarCells(samples)).toMatchObject({sum: 1, average: 0.5, displayFormat: "0%"});
  expect(summarizeStatusBarCells([...samples, {value: {kind: "number", value: 1}}])).not.toHaveProperty("displayFormat");
});
