import {expect, it, vi} from "vitest";
vi.mock("@msheet/session", () => {throw Error("Use current session");});
import {createWorkbookSession, loadWorkbookSession, getWorkbookTableFilterHeadersReadModel} from "@msheet/session/runtime";
import {RuntimeWorkbookXlsxAdapter} from "@msheet/workbook-xlsx/runtime";
import {getCellBorderStyle} from "@msheet/core/borders";
import type {Immutable} from "@msheet/core/owned-data";
import type {WorkbookDocument} from "@msheet/workbook-runtime";
import type {CellCommentThread} from "@msheet/core/types";
const THREAD: CellCommentThread = {persons: [{id: "11111111-1111-4111-8111-111111111111", displayName: "Ada", userId: "ada@example.com"}], comments: [{id: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa", personId: "11111111-1111-4111-8111-111111111111", createdAt: "2026-08-21T09:00:00.000Z", text: "Moved review comment"}]};
it.each(["copy/paste", "cut/paste", "cell shift"] as const)("preserves the original supported post-%s XLSX semantics", async kind => {
  const s = createWorkbookSession({rows: 24, cols: 14}, error => {throw error;}), sheetId = "sheet-1";
  try {
    if (kind === "copy/paste") {
      expect(await s.execute({kind: "workbook.batch", commands: [
        {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "4"}, {row: 0, col: 1, input: "=A1*2"}, {row: 1, col: 0, input: "Allowed"}, {row: 1, col: 1, input: "Review"}]},
        {kind: "cells.format", sheetId, writes: [{row: 0, col: 1, format: {bgColor: "#d1fae5", bold: true, textColor: "#14532d"}}]},
        {kind: "cells.borders", sheetId, writes: [{row: 0, col: 1, side: "top", style: {color: "#dc2626", lineStyle: "solid", width: 3}}]},
        {kind: "dataValidation.create", sheetId, definition: {allowBlank: false, invalidBehavior: "reject", ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}], condition: {kind: "list", values: ["Allowed"], source: {kind: "literal", values: ["Allowed"]}}}},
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
        {kind: "dataValidation.create", sheetId, definition: {allowBlank: true, invalidBehavior: "reject", ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 1}}], condition: {kind: "list", values: ["Shifted"], source: {kind: "literal", values: ["Shifted"]}}}},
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
    const source = s.snapshot().workbook.document(), adapter = new RuntimeWorkbookXlsxAdapter({}), exported = await adapter.export(source), imported = await adapter.import(exported.bytes);
    const expectedDiagnostics = kind === "copy/paste" ? [] : [{severity: "warning", code: "hyperlinks", message: "Colorless hyperlink fonts retain the supported hyperlink presentation; Excel named hyperlink styles are not preserved."}];
    expect(exported.diagnostics).toEqual(expectedDiagnostics); expect(imported.diagnostics).toEqual(expectedDiagnostics); expect(projectWorkbook(imported.document)).toEqual(projectWorkbook(source));
    const loaded = loadWorkbookSession(imported.document, {}, error => {throw error;});
    if (loaded.status !== "loaded") throw Error("XLSX mutated document should reload");
    try {expect(projectWorkbook(loaded.session.snapshot().workbook.document())).toEqual(projectWorkbook(source));} finally {loaded.session.dispose();}
  } finally {s.dispose();}
});

function projectCell(cell: Immutable<WorkbookDocument>["sheets"][string]["cells"][number]["data"]) {
  const projected: Record<string, unknown> = { input: cell.content?.kind === "formula" ? cell.content.formula : cell.content?.input ?? "" };
  if (cell.format) projected.format = cell.format;
  if (cell.hyperlink) projected.hyperlink = cell.hyperlink;
  if (cell.note) projected.note = cell.note;
  if (cell.commentThread) projected.commentThread = cell.commentThread;
  return projected;
}

function projectWorkbook(document: Immutable<WorkbookDocument>) {
  const sheets = document.sheetOrder.map((sheetId) => {
    const sheet = document.sheets[sheetId]!;
    const borders: Record<string, unknown> = {};
    for (let row = 0; row <= 12; row += 1) {
      for (let col = 0; col <= 10; col += 1) {
        for (const side of ["top", "right", "bottom", "left"] as const) {
          const style = getCellBorderStyle(sheet.borderEdges, row, col, side);
          if (style) borders[`${row},${col}:${side}`] = style;
        }
      }
    }
    return {
      borders,
      cells: Object.fromEntries(
        sheet.cells.map(({row, col, data}) => [`${row},${col}`, data] as const)
          .sort(([left], [right]) => left.localeCompare(right))
          .map(([key, cell]) => [key, projectCell(cell)]),
      ),
      dataValidationRules: (sheet.dataValidationRules ?? []).map((rule) => ({
        allowBlank: rule.allowBlank,
        condition: rule.condition,
        invalidBehavior: rule.invalidBehavior,
        ...(rule.presentation ? { presentation: rule.presentation } : {}),
        ranges: rule.ranges,
      })).sort((left, right) => (
        left.ranges[0]!.start.row - right.ranges[0]!.start.row
        || left.ranges[0]!.start.col - right.ranges[0]!.start.col
      )),
      filters: sheet.filters,
      merges: Object.values(sheet.merges).sort((left, right) => (
        left.start.row - right.start.row || left.start.col - right.start.col
      )),
      name: sheet.name,
    };
  });
  const tables = Object.values(document.tables ?? {}).map((table) => ({
    columns: table.columns.map((column) => ({ name: column.name })),
    filter: table.filter,
    hasHeaders: table.hasHeaders,
    name: table.name,
    range: table.range,
    sheetName: document.sheets[table.sheetId]?.name,
    showTotals: table.showTotals,
    style: table.style,
  })).sort((left, right) => left.name.localeCompare(right.name));
  return { sheets, tables };
}

