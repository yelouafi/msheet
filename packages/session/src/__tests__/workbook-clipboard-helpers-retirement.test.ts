import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
import {parseTSV, stringifyTSV} from "../clipboard-text";
import {getCellBorderStyle} from "@msheet/core/borders";
const sheetId = "sheet-1";
const create = () => createWorkbookSession({rows: 8, cols: 8}, error => {throw error;});
type Session = ReturnType<typeof create>;
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
async function rich(s: Session, width: number, invalidBehavior: "warn" | "reject") {
  await s.pasteText("A");
  await s.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true}}]});
  await s.execute({kind: "cells.borders", sheetId, writes: [{row: 0, col: 0, side: "top", style: {color: "#112233", lineStyle: "dashed", width: 2}}]});
  expect(await s.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(0, 0)], condition: {type: "text", operator: "contains", value: "A"}, format: {italic: true}}})).toMatchObject({status: "committed"});
  expect(await s.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 0)], condition: {kind: "list", source: {kind: "literal", values: ["A", "B"]}}, invalidBehavior, allowBlank: true}})).toMatchObject({status: "committed"});
  await s.execute({kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 0, size: width}]});
  s.goTo("A1"); expect(s.copySelection()).toMatchObject({status: "copied", text: "A"});
}
it("round-trips the original quoted TSV fields", () => {
  const rows = [["plain", "with\ttab"], ["with\nline", 'with "quote"']];
  expect(parseTSV(stringifyTSV(rows))).toEqual(rows);
});
it("parses the original empty, escaped, multiline and unquoted quote fields", () => {
  expect(parseTSV('""\t"a""b"\r\nplain"quote"\t"line\nvalue"\n')).toEqual([["", 'a"b'], ['plain"quote"', "line\nvalue"]]);
});
it("owns the original rich clipboard metadata independently of exported clones", async () => {
  const s = create();
  try {
    await rich(s, 120, "reject");
    // Include the original default-width second column as current canonical omission.
    s.goTo("A1:B1"); s.copySelection();
    const original = s.exportClipboardDocuments()!;
    const clone = JSON.parse(JSON.stringify(original));
    const sheet = clone[0].sheet;
    expect(sheet.name).toBe("Sheet1");
    sheet.cells[0].data.format.bold = false;
    sheet.borderEdges["h:0:0"].end.style.color = "#ffffff";
    sheet.conditionalFormats[0].ranges[0].start.row = 4;
    sheet.dataValidationRules[0].condition.source.values[0] = "Changed";
    sheet.columnWidths[0] = 240;
    expect(s.exportClipboardDocuments()).toEqual(original);
    const kept = s.exportClipboardDocuments()![0].sheet;
    expect(kept.cells[0].data.format?.bold).toBe(true);
    expect(getCellBorderStyle(kept.borderEdges, 0, 0, "top")?.color).toBe("#112233");
    expect(kept.conditionalFormats?.[0].ranges[0].start.row).toBe(0);
    expect(kept.dataValidationRules?.[0].condition).toMatchObject({source: {values: ["A", "B"]}});
    expect(kept.columnWidths).toEqual({0: 120});
  } finally {s.dispose();}
});
it("captures the original rich stores and rejects malformed source identity metadata", async () => {
  const s = create();
  try {
    await rich(s, 144, "warn");
    const documents = s.exportClipboardDocuments()!; const sheet = documents[0].sheet;
    expect(sheet.cells[0].data).toMatchObject({content: {input: "A"}, format: {bold: true}});
    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "top")).toMatchObject({color: "#112233", lineStyle: "dashed", width: 2});
    expect(sheet.conditionalFormats).toHaveLength(1); expect(sheet.dataValidationRules).toHaveLength(1);
    expect(sheet.columnWidths).toEqual({0: 144}); expect(sheet.name).toBe("Sheet1");
    expect(sheet).not.toHaveProperty("merges");
    s.goTo("D4"); const before = s.snapshot();
    for (const mutation of [(d: any) => {delete d[0].sheet.name;}, (d: any) => {d[0].copySource = {runtimeIdentity: "foreign"};}]) {
      const invalid = JSON.parse(JSON.stringify(documents)); mutation(invalid);
      expect(await s.pasteClipboardDocuments(invalid)).toMatchObject({status: "rejected", code: "invalidClipboardDocument"});
      expect(s.snapshot()).toBe(before);
    }
  } finally {s.dispose();}
});
it("keeps the original clipboard when copy or cut intersects a merge", async () => {
  const s = create();
  try {
    await s.pasteText("existing clipboard"); s.copySelection(); const clipboard = s.snapshot().clipboard;
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "merged source"}]});
    expect(await s.execute({kind: "cells.merge", sheetId, range: range(2, 2, 2, 3), mode: "all", coveredContent: "discard"})).toMatchObject({status: "committed"});
    s.goTo("C3:D3"); const before = s.snapshot();
    for (const result of [s.copySelection(), s.cutSelection()]) {expect(result).toMatchObject({status: "rejected"}); expect(result).not.toHaveProperty("text");}
    expect(s.snapshot()).toBe(before); expect(s.snapshot().clipboard).toBe(clipboard);
    expect(s.snapshot().clipboard?.mode).toBe("copy");
  } finally {s.dispose();}
});
it("rejects the original cut after its live source is merged without changing state", async () => {
  const s = create();
  try {
    await s.pasteText("cut source\tcovered source"); s.goTo("A1:B1"); s.cutSelection();
    expect(await s.execute({kind: "cells.merge", sheetId, range: range(0, 0, 0, 1), mode: "all", coveredContent: "discard"})).toMatchObject({status: "committed"});
    s.goTo("E5"); const before = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "rejected", code: "staleCutSource"});
    expect(s.snapshot()).toBe(before);
    expect(s.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("cut source");
    expect(s.snapshot().workbook.sheet(sheetId).merges).toEqual({"0,0": range(0, 0, 0, 1)});
    expect(s.snapshot().workbook.cell(sheetId, {row: 4, col: 4})).toBeUndefined();
  } finally {s.dispose();}
});
it("serializes the original blank, text, boolean and numeric scalars through current copy", async () => {
  const s = create();
  try {
    await s.pasteText("\thello\tTRUE\t12.5"); s.goTo("A1:D1");
    expect(s.copySelection()).toMatchObject({status: "copied", text: "\thello\tTRUE\t12.5"});
  } finally {s.dispose();}
});
