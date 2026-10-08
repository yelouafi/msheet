import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("@msheet/session", () => {throw Error("Use current session");});
import {createWorkbookSession, loadWorkbookSession, getWorkbookTableFilterHeadersReadModel} from "@msheet/session/runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import type {CellCommentThread} from "@msheet/core/types";
const THREAD: CellCommentThread = {persons: [{id: "11111111-1111-4111-8111-111111111111", displayName: "Ada", userId: "ada@example.com"}], comments: [{id: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa", personId: "11111111-1111-4111-8111-111111111111", createdAt: "2026-08-21T09:00:00.000Z", text: "Moved review comment"}]};
it.each(["copy/paste", "cut/paste", "cell shift"] as const)("preserves the original complete post-%s native document exactly", async kind => {
  const s = createWorkbookSession({rows: 24, cols: 14}, error => {throw error;}), sheetId = "sheet-1";
  try {
    if (kind === "copy/paste") {
      expect(await s.execute({kind: "workbook.batch", commands: [
        {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "4"}, {row: 0, col: 1, input: "=A1*2"}, {row: 1, col: 0, input: "Allowed"}, {row: 1, col: 1, input: "Review"}]},
        {kind: "cells.format", sheetId, writes: [{row: 0, col: 1, format: {bgColor: "#d1fae5", bold: true, textColor: "#14532d"}}]},
        {kind: "cells.borders", sheetId, writes: [{row: 0, col: 1, side: "top", style: {color: "#dc2626", lineStyle: "solid", width: 3}}]},
        {kind: "dataValidation.create", sheetId, definition: {allowBlank: false, invalidBehavior: "reject", ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}], condition: {kind: "list", source: {kind: "literal", values: ["Allowed"]}}}},
        {kind: "cells.annotate", sheetId, writes: [{row: 1, col: 0, note: {author: "Ada", text: "Copied note"}}, {row: 1, col: 1, hyperlink: {kind: "external", target: "https://example.com/review", tooltip: "Open review"}}]},
      ]})).toMatchObject({status: "committed"});
      s.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}]}); s.copySelection(); s.selectCell(sheetId, {row: 3, col: 3});
      expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
      expect(s.snapshot().workbook.cell(sheetId, {row: 3, col: 4})?.input).toBe("=D4*2");
      expect(s.snapshot().workbook.cell(sheetId, {row: 4, col: 3})?.note).toEqual({author: "Ada", text: "Copied note"});
      expect(s.snapshot().workbook.cell(sheetId, {row: 4, col: 4})?.hyperlink).toMatchObject({target: "https://example.com/review"});
      expect(s.snapshot().workbook.dataValidation(sheetId, {row: 4, col: 3})?.rule.condition).toMatchObject({kind: "list", source: {kind: "literal", values: ["Allowed"]}});
    } else if (kind === "cut/paste") {
      expect(await s.execute({kind: "workbook.batch", commands: [
        {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "100"}, {row: 5, col: 0, input: "7"}, {row: 5, col: 1, input: "=A6+$A$1"}]},
        {kind: "cells.format", sheetId, writes: [{row: 5, col: 1, format: {bgColor: "#dbeafe", italic: true}}]},
        {kind: "cells.annotate", sheetId, writes: [{row: 5, col: 1, hyperlink: {kind: "external", target: "mailto:review@example.com"}, commentThread: THREAD}]},
        {kind: "dataValidation.create", sheetId, definition: {allowBlank: false, invalidBehavior: "reject", ranges: [{start: {row: 5, col: 0}, end: {row: 5, col: 0}}], condition: {kind: "number", mode: "wholeNumber", operator: "between", operand: {kind: "literal", value: 1}, operand2: {kind: "literal", value: 10}}}},
      ]})).toMatchObject({status: "committed"});
      s.select(sheetId, {activeCell: {row: 5, col: 0}, ranges: [{start: {row: 5, col: 0}, end: {row: 5, col: 1}}]}); s.cutSelection(); s.selectCell(sheetId, {row: 5, col: 5});
      expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
      expect(s.snapshot().workbook.cell(sheetId, {row: 5, col: 0})).toBeUndefined(); expect(s.snapshot().workbook.cell(sheetId, {row: 5, col: 1})).toBeUndefined();
      expect(s.snapshot().workbook.cell(sheetId, {row: 5, col: 6})).toMatchObject({input: "=F6+$A$1", commentThread: THREAD});
      expect(s.snapshot().workbook.dataValidation(sheetId, {row: 5, col: 5})?.rule.condition).toMatchObject({kind: "number", mode: "wholeNumber", operator: "between"});
    } else {
      expect(await s.execute({kind: "workbook.batch", commands: [
        {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "10"}, {row: 0, col: 3, input: "=A1*2"}, {row: 1, col: 0, input: "Shifted"}, ...[["Status", "Qty", "Amount"], ["Open", "2", "20"], ["Closed", "3", "30"]].flatMap((values, offset) => values.map((input, col) => ({row: 4 + offset, col, input})))]},
        {kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {bgColor: "#fee2e2", bold: true}}]},
        {kind: "cells.borders", sheetId, writes: [{row: 1, col: 0, side: "top", style: {color: "#dc2626", lineStyle: "solid", width: 3}}]},
        {kind: "cells.annotate", sheetId, writes: [{row: 1, col: 0, hyperlink: {kind: "external", target: "https://example.com/shifted"}, note: {author: "Grace", text: "Shift this cell"}}]},
        {kind: "dataValidation.create", sheetId, definition: {allowBlank: true, invalidBehavior: "reject", ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 1}}], condition: {kind: "list", source: {kind: "literal", values: ["Shifted"]}}}},
        {kind: "table.create", sheetId, name: "ShiftTable", start: {row: 4, col: 0}, end: {row: 6, col: 2}, hasHeaders: true},
        {kind: "cells.merge", sheetId, range: {start: {row: 9, col: 0}, end: {row: 9, col: 1}}, mode: "all", coveredContent: "reject"},
      ]})).toMatchObject({status: "committed"});
      const header = getWorkbookTableFilterHeadersReadModel(s.snapshot())[0];
      expect(await s.execute({...header.clearCommand, criterion: {type: "equals", value: "Open"}})).toMatchObject({status: "committed"});
      s.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 2}}]});
      expect(await s.execute({kind: "session.shiftSelectionCells", axis: "row", operation: "insert"})).toMatchObject({status: "committed"});
      expect(s.snapshot().workbook.cell(sheetId, {row: 0, col: 0})).toBeUndefined();
      expect(s.snapshot().workbook.cell(sheetId, {row: 0, col: 3})?.input).toBe("=A2*2");
      expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 0})).toMatchObject({input: "Shifted", note: {author: "Grace", text: "Shift this cell"}});
      const table = Object.values(s.snapshot().workbook.tables)[0];
      expect(table.range).toEqual({start: {row: 5, col: 0}, end: {row: 7, col: 2}});
      expect(table.filter?.criteria[0]).toEqual({type: "equals", value: "Open"});
      expect(Object.values(s.snapshot().workbook.sheet(sheetId).merges)).toContainEqual({start: {row: 10, col: 0}, end: {row: 10, col: 1}});
    }
    const source = s.snapshot().workbook.document(), adapter = new RuntimeMsheetFormatAdapter({}), exported = await adapter.export(source), imported = await adapter.import(exported.bytes);
    expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]); expect(imported.document).toEqual(source);
    const loaded = loadWorkbookSession(imported.document, {}, error => {throw error;});
    if (loaded.status !== "loaded") throw Error("Native mutated document should reload");
    try {expect(loaded.session.snapshot().workbook.document()).toEqual(source);} finally {loaded.session.dispose();}
  } finally {s.dispose();}
});
