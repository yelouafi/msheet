import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Fill must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Fill must use current session");});
import {createWorkbookSession} from "../runtime";
import {getCellBorderStyle} from "@msheet/core/borders";
import {RANGE_MUTATION_CASE_SEEDS, RANGE_MUTATION_THREAD, ReplayableRangeMutationCase} from "./helpers/range-mutation-metamorphic";
import {expectCopiedCommentThread} from "./helpers/copied-comment-thread";
const id = "sheet-1";
it.each(RANGE_MUTATION_CASE_SEEDS.slice(0, 4))("preserves fill metadata and hidden rows with exact history for seed %s", async seed => {
  const session = createWorkbookSession({rows: 24, cols: 12}, error => {throw error;});
  try {
    const multiplier = new ReplayableRangeMutationCase(seed).integer(2, 5);
    await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "=B1*2"}, ...Array.from({length: 4}, (_, row) => ({row, col: 1, input: String(multiplier + row)})), ...["Header", "keep", "keep", "hide"].map((input, row) => ({row, col: 2, input}))]});
    await session.execute({kind: "cells.annotate", sheetId: id, writes: [{row: 0, col: 0, hyperlink: {kind: "external", target: "https://fill.example.test"}, note: {author: "Fill", text: `seed:${seed}`}, commentThread: RANGE_MUTATION_THREAD}]});
    await session.execute({kind: "cells.formatRanges", sheetId: id, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], format: {bgColor: "#fde68a", bold: true}});
    await session.execute({kind: "cells.borders", sheetId: id, writes: [{row: 0, col: 0, side: "left", style: {color: "#d97706", lineStyle: "dotted", width: 2}}]});
    await session.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {kind: "list", source: {kind: "literal", values: Array.from({length: 4}, (_, i) => String((multiplier + i) * 2))}}, invalidBehavior: "warn", allowBlank: true}});
    await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 2, hidden: true}]});
    await session.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, range: {start: {row: 0, col: 2}, end: {row: 3, col: 2}}, criteria: {2: {type: "oneOf", values: ["keep"]}}});
    session.goTo("A1:A4"); session.clearHistory();
    const before = session.snapshot();
    expect((await session.fillSelection({kind: "copy", direction: "down"})).status).toBe("committed");
    const after = session.snapshot();
    for (let row = 0; row < 4; row++) {
      expect(after.workbook.cell(id, {row, col: 0})).toMatchObject({input: `=B${row + 1}*2`, value: {kind: "number", value: (multiplier + row) * 2}, hyperlink: {target: "https://fill.example.test"}, note: {author: "Fill", text: `seed:${seed}`}});
      const thread = after.workbook.cell(id, {row, col: 0})?.commentThread;
      if (row === 0) expect(thread).toEqual(RANGE_MUTATION_THREAD);
      else expectCopiedCommentThread(thread, RANGE_MUTATION_THREAD);
      expect(after.workbook.formats(id, {start: {row, col: 0}, end: {row, col: 0}})[0]?.format).toMatchObject({bgColor: "#fde68a", bold: true});
      expect(getCellBorderStyle(after.workbook.sheet(id).borderEdges, row, 0, "left")).toMatchObject({color: "#d97706", lineStyle: "dotted", width: 2});
      expect(after.workbook.dataValidation(id, {row, col: 0})?.rule.condition).toMatchObject({kind: "list"});
    }
    expect(after.workbook.sheet(id).hiddenRows).toEqual({2: true}); expect(after.workbook.sheet(id).filteredRows).toEqual({3: true});
    expect(after.history.undoDepth).toBe(1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().selection).toEqual(before.selection);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(session.snapshot().selection).toEqual(after.selection);
  } finally {session.dispose();}
});
it.each(["merge", "pivot"] as const)("rejects fill of %s output without changing document, history or clipboard", async owner => {
  const session = createWorkbookSession({rows: 24, cols: 12}, error => {throw error;});
  try {
    await session.pasteText("Region\tSales\nEast\t10\nWest\t20");
    if (owner === "merge") await session.execute({kind: "cells.merge", sheetId: id, range: {start: {row: 7, col: 0}, end: {row: 8, col: 0}}, mode: "all", coveredContent: "reject"});
    else expect((await session.execute({kind: "pivot.create", name: "Report", sheetId: id, anchor: {row: 7, col: 0}, source: {kind: "range", sheetId: id, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"]}, definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    session.goTo("A1"); session.copySelection(); session.goTo("A8:A9");
    const before = session.snapshot();
    expect((await session.fillSelection({kind: "copy", direction: "down"})).status).toBe("rejected");
    const after = session.snapshot();
    expect(after.workbook).toBe(before.workbook); expect(after.history).toEqual(before.history); expect(after.selection).toEqual(before.selection);
    expect(after.clipboard).toBe(before.clipboard); expect(after.clipboardOverlayVisible).toBe(before.clipboardOverlayVisible);
  } finally {session.dispose();}
});
