import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Painter contracts must not load the legacy engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Painter contracts must use the current session");});
import {getCellBorderStyle} from "@msheet/core/borders";
import {createWorkbookSession, loadWorkbookSession} from "../runtime";
const sheetId = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
it("tiles captured borders and conditions while preserving destination formulas, validation and widths through history and reload", async () => {
  const s = createWorkbookSession({rows: 16, cols: 12}, () => {});
  try {
    await s.pasteText('Source A\t=A1&" source"');
    s.selectCell(sheetId, {row: 0, col: 0}); await s.formatSelection({bold: true, displayFormat: "#,##0.00", textColor: "#123456"});
    s.selectCell(sheetId, {row: 0, col: 1}); await s.formatSelection({bgColor: "#ffee88", italic: true}); await s.applyBorderPreset("top");
    await s.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(0, 1)], condition: {type: "formula", formula: "=A1>0"}, format: {textColor: "#aa0000"}}});
    await s.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 1)], condition: {kind: "list", source: {kind: "literal", values: ["Source A"]}}, invalidBehavior: "reject", allowBlank: true}});
    await s.execute({kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 0, size: 180}, {index: 3, size: 77}]});
    s.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 1)]}); expect(s.captureFormatPainter().status).toBe("captured");
    await s.execute({kind: "cells.write", sheetId, writes: [3, 4].flatMap(row => [3, 4, 5, 6].map(col => ({row, col, input: row === 3 && col === 4 ? '=D4&" kept"' : `Destination ${row},${col}`})))});
    await s.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(3, 4)], condition: {kind: "list", source: {kind: "literal", values: ["kept"]}}, invalidBehavior: "warn", allowBlank: true}});
    s.select(sheetId, {activeCell: {row: 3, col: 3}, ranges: [range(3, 3, 4, 6)]}); const before = s.snapshot();
    expect((await s.paintFormats()).status).toBe("committed"); const after = s.snapshot();
    expect(after.formatPainter).toBeNull(); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(after.workbook.cell(sheetId, {row: 3, col: 3})).toMatchObject({input: "Destination 3,3", format: {bold: true, displayFormat: "#,##0.00", textColor: "#123456"}});
    expect(after.workbook.cell(sheetId, {row: 3, col: 4})).toMatchObject({input: '=D4&" kept"', format: {bgColor: "#ffee88", italic: true}});
    expect(after.workbook.cell(sheetId, {row: 4, col: 5})?.format).toMatchObject({bold: true, displayFormat: "#,##0.00"});
    expect(getCellBorderStyle(after.workbook.sheet(sheetId).borderEdges, 4, 6, "top")).toMatchObject({color: "#111827", width: 1});
    expect(after.workbook.dataValidation(sheetId, {row: 3, col: 4})?.rule.condition).toMatchObject({kind: "list", source: {kind: "literal", values: ["kept"]}});
    expect(after.workbook.sheet(sheetId).columnWidths[3]).toBe(77); expect(after.workbook.sheet(sheetId).merges).toEqual({});
    const rules = after.workbook.sheet(sheetId).conditionalFormats;
    for (const [row, col] of [[3, 4], [4, 6]]) expect(rules?.some(rule => rule.condition.type === "formula" && rule.ranges.some(r =>
      r.start.row <= row && r.end.row >= row && r.start.col <= col && r.end.col >= col))).toBe(true);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(after.workbook.document())), {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error("Expected load");
    try {
      expect(loaded.session.snapshot().workbook.document()).toEqual(after.workbook.document());
      for (const [first, second] of [["1", "-1"], ["-1", "1"]]) {
        await loaded.session.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 3, input: first}, {row: 4, col: 5, input: second}]});
        const workbook = loaded.session.snapshot().workbook;
        expect(workbook.formats(sheetId, range(3, 4))[0]?.format?.textColor).toBe(first === "1" ? "#aa0000" : undefined);
        expect(workbook.formats(sheetId, range(4, 6))[0]?.format?.textColor).toBe(second === "1" ? "#aa0000" : undefined);
      }
    } finally {loaded.session.dispose();}
  } finally {s.dispose();}
});
it("rebases every formula-bearing condition when capturing only the second source cell", async () => {
  const s = createWorkbookSession({rows: 16, cols: 12}, () => {});
  try {
    await s.pasteText("1\t2");
    const conditions = [
      {condition: {type: "formula", formula: "=A1>0"} as const, format: {bold: true}},
      {condition: {type: "cellValue", operator: "greaterThan", value: {kind: "formula", formula: "=A1+1"}} as const, format: {italic: true}},
      {condition: {type: "colorScale", minColor: "#f8696b", min: {type: "formula", value: {kind: "formula", formula: "=A1"}}, maxColor: "#63be7b", max: {type: "formula", value: {kind: "formula", formula: "=B1"}}} as const, format: {}},
    ];
    for (const definition of conditions) expect((await s.execute({kind: "conditionalFormat.create", sheetId, definition: {...definition, ranges: [range(0, 0, 0, 1)]}})).status).toBe("committed");
    s.selectCell(sheetId, {row: 0, col: 1}); expect(s.captureFormatPainter().status).toBe("captured");
    s.selectCell(sheetId, {row: 3, col: 3}); expect((await s.paintFormats()).status).toBe("committed");
    const rules = s.snapshot().workbook.sheet(sheetId).conditionalFormats?.filter(rule => rule.ranges.some(r => r.start.row === 3));
    expect(rules?.find(rule => rule.condition.type === "formula")?.condition).toEqual({type: "formula", formula: "=D4>0"});
    expect(rules?.find(rule => rule.condition.type === "cellValue")?.condition).toEqual({type: "cellValue", operator: "greaterThan", value: {kind: "formula", formula: "=D4+1"}});
    expect(rules?.find(rule => rule.condition.type === "colorScale")?.condition).toEqual({type: "colorScale", minColor: "#f8696b", min: {type: "formula", value: {kind: "formula", formula: "=D4"}}, maxColor: "#63be7b", max: {type: "formula", value: {kind: "formula", formula: "=E4"}}});
  } finally {s.dispose();}
});
it("paints both cells of a merged destination and restores formatting without removing its merge", async () => {
  const s = createWorkbookSession({rows: 16, cols: 12}, () => {});
  try {
    await s.formatSelection({bold: true, displayFormat: "#,##0.00"}); await s.applyBorderPreset("outer"); s.captureFormatPainter();
    await s.execute({kind: "cells.merge", sheetId, range: range(3, 3, 3, 4), mode: "all", coveredContent: "reject"});
    s.select(sheetId, {activeCell: {row: 3, col: 3}, ranges: [range(3, 3, 3, 4)]}); const before = s.snapshot();
    expect((await s.paintFormats()).status).toBe("committed");
    expect(s.snapshot().formatPainter).toBeNull(); expect(s.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    for (const col of [3, 4]) expect(s.snapshot().workbook.cell(sheetId, {row: 3, col})?.format).toMatchObject({bold: true, displayFormat: "#,##0.00"});
    expect(getCellBorderStyle(s.snapshot().workbook.sheet(sheetId).borderEdges, 3, 3, "top")).toMatchObject({color: "#111827", width: 1});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  } finally {s.dispose();}
});
