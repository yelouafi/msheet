import {presentCellFormat} from "@msheet/core/cell-format";
import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";

it("preserves overlapping conditional-format order and stop-if-true when inserting a copy", async () => {
  const session = createWorkbookSession({rows: 12, cols: 12}, error => {throw error;});
  const sourceId = "sheet-1", source = {row: 0, col: 0}, target = {row: 4, col: 4};
  try {
    await session.execute({kind: "cells.write", sheetId: sourceId, writes: [{...source, input: "Match"}]});
    for (const rule of [
      {format: {bgColor: "#2563eb", italic: true}},
      {format: {bgColor: "#dc2626", bold: true}, stopIfTrue: true},
    ]) expect(await session.execute({kind: "conditionalFormat.create", position: "first", sheetId: sourceId, definition: {
      ranges: [{start: source, end: source}], condition: {type: "text", operator: "contains", value: "Match"}, ...rule,
    }})).toMatchObject({status: "committed"});
    const sourceRules = session.snapshot().workbook.sheet(sourceId).conditionalFormats!;
    expect(sourceRules.map(rule => rule.format.bgColor)).toEqual(["#dc2626", "#2563eb"]);
    session.goTo("A1"); expect(session.copySelection()).toMatchObject({status: "copied"});
    await session.createSheet("Target");
    const targetId = session.snapshot().activeSheetId;
    session.goTo("E5"); const before = session.snapshot();
    expect(await session.execute({kind: "session.insertCopiedCells", shift: "down"})).toMatchObject({status: "committed"});
    const after = session.snapshot(), targetRules = after.workbook.sheet(targetId).conditionalFormats!;
    expect(targetRules.map(rule => ({bgColor: rule.format.bgColor, priority: rule.priority, stopIfTrue: rule.stopIfTrue}))).toEqual([
      {bgColor: "#dc2626", priority: 0, stopIfTrue: true},
      {bgColor: "#2563eb", priority: 1, stopIfTrue: undefined},
    ]);
    for (const rule of targetRules) {
      expect(sourceRules.map(sourceRule => sourceRule.id)).not.toContain(rule.id);
      expect(rule.ranges).toEqual([{start: target, end: target}]);
    }
    const effective = presentCellFormat(after.workbook.formats(targetId, {start: target, end: target})[0].format);
    expect(effective).toMatchObject({bgColor: "#dc2626", bold: true}); expect(effective?.italic).toBeUndefined();
    expect(after.workbook.sheet(sourceId).conditionalFormats).toEqual(sourceRules);
    expect(after.clipboard).toBe(before.clipboard);
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
});
