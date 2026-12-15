import {presentCellFormat} from "@msheet/core/cell-format";
import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const sheetId = "sheet-1";
const create = () => createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
it("copies original formula, operand and icon thresholds with translated effective formatting", async () => {
  const s = create();
  try {
    await s.pasteText("1\n2");
    for (const definition of [
      {condition: {type: "formula" as const, formula: "=A1>1"}, format: {bgColor: "#fce8e6"}, ranges: [range(0, 0, 1)]},
      {condition: {type: "cellValue" as const, operator: "greaterThan" as const, value: {kind: "formula" as const, formula: "=A1-1"}}, format: {textColor: "#123456"}, ranges: [range(0, 0, 1)]},
      {condition: {type: "iconSet" as const, iconSet: "3Arrows" as const, thresholds: [
        {type: "formula" as const, value: {kind: "formula" as const, formula: "=A1"}},
        {type: "percent" as const, value: {kind: "formula" as const, formula: "=A1+1"}, inclusive: false},
      ] as const}, format: {}, ranges: [range(0, 0, 1)]},
    ]) expect(await s.execute({kind: "conditionalFormat.create", sheetId, definition})).toMatchObject({status: "committed"});
    s.goTo("A1:A2"); expect(s.copySelection()).toMatchObject({status: "copied"});
    expect(s.exportClipboardDocuments()![0].sheet.conditionalFormats).toHaveLength(3);
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 3, input: "2"}, {row: 5, col: 3, input: "0"}]});
    await s.execute({kind: "conditionalFormat.create", sheetId, definition: {condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: {textColor: "#0b8043"}, ranges: [range(4, 3, 5, 3)]}});
    s.goTo("D5"); const before = s.snapshot();
    expect(await s.pasteSpecial({mode: "formats", operation: "none", transpose: false, skipBlanks: false})).toMatchObject({status: "committed"});
    const rules = s.snapshot().workbook.sheet(sheetId).conditionalFormats!;
    const copied = rules.filter(rule => rule.ranges.some(r => r.start.row === 4 && r.start.col === 3));
    expect(rules.find(rule => rule.condition.type === "formula" && rule.ranges[0].start.row === 0)?.condition).toEqual({type: "formula", formula: "=A1>1"});
    expect(copied).toHaveLength(3);
    expect(copied.find(rule => rule.condition.type === "formula")).toMatchObject({condition: {type: "formula", formula: "=D5>1"}, ranges: [range(4, 3, 5, 3)]});
    expect(copied.find(rule => rule.condition.type === "cellValue")?.condition).toEqual({type: "cellValue", operator: "greaterThan", value: {kind: "formula", formula: "=D5-1"}});
    expect(copied.find(rule => rule.condition.type === "iconSet")?.condition).toEqual({type: "iconSet", iconSet: "3Arrows", thresholds: [
      {type: "formula", value: {kind: "formula", formula: "=D5"}},
      {type: "percent", value: {kind: "formula", formula: "=D5+1"}, inclusive: false},
    ]});
    expect(presentCellFormat(s.snapshot().workbook.format(sheetId, {row: 4, col: 3}).format)).toMatchObject({bgColor: "#fce8e6", textColor: "#123456"});
    expect(presentCellFormat(s.snapshot().workbook.format(sheetId, {row: 5, col: 3}).format)?.bgColor).toBeUndefined();
    expect(s.snapshot().workbook.cell(sheetId, {row: 4, col: 3})?.input).toBe("2");
    const after = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(s.snapshot().workbook.sheet(sheetId).conditionalFormats).toHaveLength(4);
    expect(presentCellFormat(s.snapshot().workbook.format(sheetId, {row: 4, col: 3}).format)?.textColor).toBe("#0b8043");
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
  } finally {s.dispose();}
});
it("moves original conditional-format coverage from A1 to C1 while retaining B1", async () => {
  const s = create();
  try {
    await s.pasteText("9\t9");
    await s.execute({kind: "conditionalFormat.create", sheetId, definition: {condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bgColor: "#fce8e6"}, ranges: [range(0, 0, 0, 1)]}});
    s.goTo("A1"); s.cutSelection(); s.goTo("C1"); const before = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.sheet(sheetId).conditionalFormats!.flatMap(rule => rule.ranges)).toEqual([range(0, 1, 0, 2)]);
    expect(presentCellFormat(s.snapshot().workbook.format(sheetId, {row: 0, col: 0}).format)?.bgColor).toBeUndefined();
    for (const col of [1, 2]) expect(presentCellFormat(s.snapshot().workbook.format(sheetId, {row: 0, col}).format)?.bgColor).toBe("#fce8e6");
    expect(s.snapshot().clipboard).toBeNull();
    const after = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
  } finally {s.dispose();}
});
