import {expect, it, vi} from "vitest";
import type {WorksheetFilterCriterion} from "@msheet/core/types";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, getWorkbookRangeFilterHeadersReadModel, getWorkbookToolbarFilterReadModel} from "../runtime";
const sheetId = "sheet-1";
const target = {kind: "range" as const, sheetId};
const range = (row: number, col = 0) => ({start: {row: 0, col: 0}, end: {row, col}});
const cases: {name: string; text: string; criterion: WorksheetFilterCriterion; expected: WorksheetFilterCriterion; hidden: Record<number, true>}[] = [
  {name: "multi-select values including blanks", text: "Status\nOpen\nClosed\nPending\n", criterion: {type: "oneOf", values: ["Open", "Closed"], includeBlank: true}, expected: {type: "oneOf", values: ["Open", "Closed"], includeBlank: true}, hidden: {3: true}},
  {name: "compound text conditions", text: "Status\nP1\nP2\nQ1\nR3", criterion: {type: "compound", operator: "or", criteria: [{type: "beginsWith", value: "p"}, {type: "endsWith", value: "1"}]}, expected: {type: "compound", operator: "or", criteria: [{type: "beginsWith", value: "p"}, {type: "endsWith", value: "1"}]}, hidden: {4: true}},
];
for (const fixture of cases) it(`preserves original ${fixture.name} with exact filter history`, async () => {
  const s = createWorkbookSession({}, error => {throw error;});
  try {
    await s.pasteText(fixture.text); const before = s.snapshot();
    expect(await s.execute({kind: "filter.set", target, range: range(4), criteria: {0: fixture.criterion}})).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(after.workbook.sheet(sheetId).filters.default.criteria[0]).toEqual(fixture.expected);
    expect(after.workbook.sheet(sheetId).filteredRows).toEqual(fixture.hidden);
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(s.snapshot().workbook.sheet(sheetId).filters).toEqual({}); expect(s.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({});
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
for (const color of [false, true]) it(`sorts the original filtered range by ${color ? "fill color" : "value"} with exact history`, async () => {
  const s = createWorkbookSession({}, error => {throw error;});
  try {
    await s.pasteText("Status\tAmount\nPending\t30\nOpen\t10\nClosed\t20");
    if (color) await s.execute({kind: "cells.format", sheetId, writes: [{row: 2, col: 0, format: {bgColor: "#34A853"}}]});
    await s.execute({kind: "filter.set", target, range: range(3, 1), criteria: {}});
    const before = s.snapshot(), header = getWorkbookRangeFilterHeadersReadModel(before)[0];
    const key = color ? {kind: "color" as const, col: 0, target: "bgColor" as const, color: "#34A853"} : {kind: "value" as const, col: 0, order: "asc" as const};
    expect(await s.execute({...header.sortOptions[0].command, key})).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect([1, 2, 3].map(row => [0, 1].map(col => after.workbook.cell(sheetId, {row, col})?.input))).toEqual(color
      ? [["Open", "10"], ["Pending", "30"], ["Closed", "20"]] : [["Closed", "20"], ["Open", "10"], ["Pending", "30"]]);
    expect(after.workbook.sheet(sheetId).filters.default.sort).toEqual(color ? {...key, color: "#34a853"} : key);
    if (color) expect(after.workbook.cell(sheetId, {row: 1, col: 0})?.format?.bgColor).toBe("#34a853");
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(s.snapshot().workbook.sheet(sheetId).filters.default.sort).toBeUndefined();
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
it("clears the original range filter without unhiding manually hidden rows", async () => {
  const s = createWorkbookSession({}, error => {throw error;});
  try {
    await s.pasteText("Status\nOpen\nClosed");
    await s.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 3, hidden: true}]});
    await s.execute({kind: "filter.set", target, range: range(3), criteria: {0: {type: "equals", value: "Closed"}}});
    const before = s.snapshot(), toolbar = getWorkbookToolbarFilterReadModel(before);
    expect(before.workbook.sheet(sheetId).filteredRows).toEqual({1: true, 3: true});
    expect(toolbar.canClearFilters).toBe(true);
    expect(await s.execute(toolbar.primary.command!)).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(after.workbook.sheet(sheetId).filters).toEqual({}); expect(after.workbook.sheet(sheetId).filteredRows).toEqual({});
    expect(after.workbook.sheet(sheetId).hiddenRows).toEqual({3: true}); expect(getWorkbookToolbarFilterReadModel(after).canClearFilters).toBe(false);
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
it("reapplies the original numeric filter after data edits and history navigation", async () => {
  const s = createWorkbookSession({}, error => {throw error;});
  try {
    await s.pasteText("Amount\n12\n8");
    await s.execute({kind: "filter.set", target, range: range(2), criteria: {0: {type: "greaterThanOrEqual", value: 10}}});
    const filtered = s.snapshot(); expect(filtered.workbook.sheet(sheetId).filteredRows).toEqual({2: true});
    expect(await s.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "10"}]})).toMatchObject({status: "committed"});
    const firstEdit = s.snapshot(); expect(firstEdit.workbook.sheet(sheetId).filteredRows).toEqual({});
    expect(await s.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "5"}]})).toMatchObject({status: "committed"});
    const secondEdit = s.snapshot(); expect(secondEdit.workbook.sheet(sheetId).filteredRows).toEqual({1: true});
    for (const expected of [firstEdit, filtered]) {await s.undo(); expect(s.snapshot().workbook.document()).toEqual(expected.workbook.document());}
    for (const expected of [firstEdit, secondEdit]) {await s.redo(); expect(s.snapshot().workbook.document()).toEqual(expected.workbook.document());}
  } finally {s.dispose();}
});
