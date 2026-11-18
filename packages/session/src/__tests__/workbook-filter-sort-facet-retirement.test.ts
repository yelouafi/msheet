import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, getWorkbookRangeFilterHeadersReadModel} from "../runtime";
import {RANGE_MUTATION_CASE_SEEDS, ReplayableRangeMutationCase, seedLabel} from "./helpers/range-mutation-metamorphic";
const sheetId = "sheet-1";
for (const seed of RANGE_MUTATION_CASE_SEEDS.slice(0, 4)) it(`${seedLabel(seed)} keeps the original hidden/filtered rows with annotations and exact history`, async () => {
  const s = createWorkbookSession({rows: 24, cols: 12, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  try {
    const order = new ReplayableRangeMutationCase(seed).boolean() ? "asc" : "desc", values = [3, 1, 4, 2];
    await s.pasteText("Amount\n3\n1\n4\n2");
    await s.execute({kind: "cells.write", sheetId, writes: values.map((v, i) => ({row: i + 1, col: 1, input: `row-${v}`}))});
    await s.execute({kind: "cells.annotate", sheetId, writes: values.map((v, i) => ({row: i + 1, col: 1, hyperlink: {kind: "external", target: `https://rows.example.test/${v}`}, note: {author: "Sort", text: `note-${v}`}}))});
    await s.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 3, hidden: true}]});
    await s.execute({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 4, col: 1}}, criteria: {0: {type: "greaterThanOrEqual", value: 2}}});
    const before = s.snapshot(); expect(before.workbook.sheet(sheetId).filteredRows).toEqual({2: true});
    const headers = getWorkbookRangeFilterHeadersReadModel(before);
    expect(headers).toHaveLength(2);
    expect(headers[0].sortOptions).toHaveLength(2);
    const command = headers[0].sortOptions.find(option => option.order === order)!.command;
    expect(await s.execute(command)).toMatchObject({status: "committed"});
    const after = s.snapshot(), sorted = order === "asc" ? [2, 1, 4, 3] : [3, 1, 4, 2];
    expect(after.workbook.cells(sheetId, {start: {row: 1, col: 0}, end: {row: 4, col: 1}})).toHaveLength(8);
    for (const [i, value] of sorted.entries()) {
      expect(after.workbook.cell(sheetId, {row: i + 1, col: 0})?.input).toBe(String(value));
      expect(after.workbook.cell(sheetId, {row: i + 1, col: 1})).toMatchObject({input: `row-${value}`, note: {author: "Sort", text: `note-${value}`}, hyperlink: {kind: "external", target: `https://rows.example.test/${value}`}});
    }
    expect(after.workbook.sheet(sheetId).hiddenRows).toEqual({3: true});
    expect(after.workbook.sheet(sheetId).filteredRows).toEqual({2: true});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
for (const restriction of ["merge", "pivot", "spill", "invalidColumn"] as const) for (const color of [false, true]) it(`rejects original ${restriction} ${color ? "color" : "value"} sort without document, history or clipboard damage`, async () => {
  const s = createWorkbookSession({rows: 24, cols: 12, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  try {
    let range = {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, col = 0;
    if (restriction === "merge") {
      expect(await s.execute({kind: "cells.merge", sheetId, range: {start: {row: 3, col: 3}, end: {row: 4, col: 3}}, mode: "all", coveredContent: "reject"})).toMatchObject({status: "committed"});
      range = {start: {row: 2, col: 3}, end: {row: 5, col: 3}}; col = 3;
    } else if (restriction === "pivot") {
      await s.pasteText("Region\tSales\nNorth\t10\nSouth\t20");
      expect(await s.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 7, col: 0}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"}, definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}})).toMatchObject({status: "committed"});
      range = {start: {row: 7, col: 0}, end: {row: 9, col: 1}};
    } else if (restriction === "spill") {
      await s.pasteText("Value\n=SEQUENCE(2,1,10,5)");
      expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 0})?.value).toEqual({kind: "number", value: 15});
    } else {
      await s.pasteText("Value\n2\n1"); range.end.row = 2; col = 4;
      await s.execute({kind: "filter.set", target: {kind: "range", sheetId}, range, criteria: {}});
    }
    s.goTo("F1"); await s.pasteText("clipboard sentinel"); s.copySelection();
    const before = s.snapshot(), listener = vi.fn(), unsubscribe = s.subscribe(listener);
    try {
      const key = color ? {kind: "color" as const, col, target: restriction === "pivot" ? "textColor" as const : "bgColor" as const, color: restriction === "pivot" ? "#000000" : "#ffffff"} : {kind: "value" as const, col, order: "asc" as const};
      const command = restriction === "invalidColumn" ? {...getWorkbookRangeFilterHeadersReadModel(before)[0].sortOptions[0].command, col, key} : {kind: "range.sort" as const, sheetId, range, hasHeaders: true, keys: [key]};
      expect(await s.execute(command)).toMatchObject({status: "rejected"});
      const after = s.snapshot(); expect(after.workbook).toBe(before.workbook); expect(after.history).toEqual(before.history);
      expect(after.selection).toEqual(before.selection); expect(after.clipboard).toBe(before.clipboard); expect(after.clipboardOverlayVisible).toBe(true);
      expect(listener.mock.calls).toEqual([]);
      // lint-tests-disable vacuous-every: a rejected command publishes nothing; emptiness is pinned by toEqual([]) above, the snapshot check guards any future publication
      expect(listener.mock.calls.every(([snapshot]) => snapshot.workbook === before.workbook)).toBe(true);
    } finally {unsubscribe();}
  } finally {s.dispose();}
});
