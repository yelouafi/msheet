import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, getWorkbookToolbarFilterReadModel, getWorkbookRangeFilterHeadersReadModel} from "../runtime";
import {getWorkbookCellValueFilterCommand} from "../workbook-cell-value-filter";
const sheetId = "sheet-1";
const range = {start: {row: 0, col: 0}, end: {row: 3, col: 0}};
it("keeps the original range filter header visible and matches text without case sensitivity", async () => {
  const s = createWorkbookSession({}, error => {throw error;});
  try {
    await s.pasteText("Status\nOpen\nClosed\nopen"); const before = s.snapshot();
    expect(await s.execute({kind: "filter.set", target: {kind: "range", sheetId}, range, criteria: {0: {type: "equals", value: "open"}}})).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(after.workbook.sheet(sheetId).filters.default.range).toEqual(range);
    expect(after.workbook.document().results.filteredRows[sheetId]).toEqual({2: true});
    expect(after.workbook.document().results.filteredRows[sheetId][0]).toBeUndefined();
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(s.snapshot().workbook.sheet(sheetId).filters).toEqual({}); expect(s.snapshot().workbook.document().results.filteredRows[sheetId]).toEqual({});
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
it("creates and updates the original current-region filter from semantic read models", async () => {
  const s = createWorkbookSession({}, error => {throw error;});
  try {
    await s.pasteText("Status\nOpen\nClosed\nOpen"); s.goTo("A2");
    const initial = s.snapshot(), toolbar = getWorkbookToolbarFilterReadModel(initial);
    expect(toolbar.canCreateFilter).toBe(true); expect(toolbar.primary.enabled).toBe(true);
    expect(await s.execute(toolbar.primary.command!)).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.sheet(sheetId).filters.default.range).toEqual(range);
    const created = s.snapshot(), selectedValue = getWorkbookCellValueFilterCommand(created);
    expect(selectedValue).not.toBeNull();
    expect(await s.execute(selectedValue!)).toMatchObject({status: "committed"});
    const filtered = s.snapshot();
    expect(filtered.workbook.sheet(sheetId).filters.default.criteria[0]).toEqual({type: "equals", value: "Open"});
    expect(filtered.workbook.document().results.filteredRows[sheetId]).toEqual({2: true});
    const header = getWorkbookRangeFilterHeadersReadModel(filtered)[0];
    expect(await s.execute({...header.clearCommand, criterion: {type: "equals", value: "Closed"}})).toMatchObject({status: "committed"});
    const changed = s.snapshot(); expect(changed.workbook.document().results.filteredRows[sheetId]).toEqual({1: true, 3: true});
    expect(await s.execute(getWorkbookRangeFilterHeadersReadModel(changed)[0].clearCommand)).toMatchObject({status: "committed"});
    const cleared = s.snapshot(); expect(cleared.workbook.sheet(sheetId).filters.default.criteria).toEqual({});
    expect(cleared.workbook.document().results.filteredRows[sheetId]).toEqual({}); expect(getWorkbookToolbarFilterReadModel(cleared).canClearFilters).toBe(true);
    expect(cleared.history.undoDepth).toBe(initial.history.undoDepth + 4);
    for (const expected of [changed, filtered, created, initial]) {
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(expected.workbook.document()); expect(s.snapshot().selection).toEqual(expected.selection);
    }
    for (const expected of [created, filtered, changed, cleared]) {
      await s.redo(); expect(s.snapshot().workbook.document()).toEqual(expected.workbook.document()); expect(s.snapshot().selection).toEqual(expected.selection);
    }
  } finally {s.dispose();}
});
