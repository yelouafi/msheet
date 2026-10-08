import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {getCellBorderStyle} from "@msheet/core/borders";
import {coordToLabel} from "@msheet/core/cell-address";
import {createWorkbookSession} from "../runtime";
import {RANGE_MUTATION_CASE_SEEDS, RANGE_MUTATION_THREAD, ReplayableRangeMutationCase, seedLabel} from "./helpers/range-mutation-metamorphic";
import {expectCopiedCommentThread} from "./helpers/copied-comment-thread";
for (const seed of RANGE_MUTATION_CASE_SEEDS) it(`${seedLabel(seed)} original rich paste isolates payload and preserves ownership/history`, async () => {
  const generated = new ReplayableRangeMutationCase(seed), crossSheet = generated.boolean(), cut = generated.boolean(), value = generated.integer(11, 97);
  const s = createWorkbookSession({rows: 24, cols: 12}, error => {throw error;}), sourceId = "sheet-1";
  try {
    await s.execute({kind: "sheet.rename", sheetId: sourceId, name: "Source Data"});
    expect(await s.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: sourceId, writes: [{row: 1, col: 1, input: String(value)}, {row: 1, col: 2, input: "=B2*2"}, {row: 1, col: 5, input: "=C2"}]},
      {kind: "cells.annotate", sheetId: sourceId, writes: [{row: 1, col: 1, note: {author: "Ada", text: `seed:${value}`}, commentThread: RANGE_MUTATION_THREAD}, {row: 1, col: 2, hyperlink: {kind: "external", target: `https://example.test/${value}`, tooltip: "Seed link"}}]},
      {kind: "cells.format", sheetId: sourceId, writes: [1, 2].map(col => ({row: 1, col, format: {bgColor: "#fef3c7", bold: true}}))},
      {kind: "cells.borders", sheetId: sourceId, writes: [{row: 1, col: 1, side: "top", style: {color: "#dc2626", lineStyle: "dashed", width: 2}}]},
      {kind: "dataValidation.create", sheetId: sourceId, definition: {ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}], allowBlank: false, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: [String(value)]}}}},
    ]})).toMatchObject({status: "committed"});
    if (crossSheet) await s.execute({kind: "sheet.create", name: "Target Data"});
    const targetId = crossSheet ? s.snapshot().workbook.sheets.find(sheet => sheet.name === "Target Data")!.id : sourceId;
    const target = crossSheet ? {row: generated.integer(4, 6), col: generated.integer(2, 3)} : {row: 1, col: 2};
    const formulaTarget = {...target, col: target.col + 1};
    if (crossSheet) expect(await s.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: targetId, writes: [{...target, input: "previous"}, {...formulaTarget, input: "annotated target"}]},
      {kind: "cells.annotate", sheetId: targetId, writes: [{...formulaTarget, note: {author: "Destination", text: "must be cleared"}, commentThread: RANGE_MUTATION_THREAD}]},
    ]})).toMatchObject({status: "committed"});
    await s.clearHistory(); s.select(sourceId, {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 2}}]});
    expect(cut ? s.cutSelection() : s.copySelection()).toMatchObject({status: cut ? "cut" : "copied"});
    const original = s.exportClipboardDocuments()!, clone = JSON.parse(JSON.stringify(original)), payloadCell = clone[0].sheet.cells.find((cell: {row: number; col: number}) => cell.row === 1 && cell.col === 1).data;
    expect(payloadCell).toMatchObject({note: {author: "Ada"}, commentThread: RANGE_MUTATION_THREAD});
    payloadCell.note.text = "mutated payload clone"; payloadCell.commentThread.persons[0].displayName = "mutated payload clone"; payloadCell.commentThread.comments[0].mentions[0].length = 1;
    expect(s.exportClipboardDocuments()).toEqual(original);
    expect(s.snapshot().workbook.cell(sourceId, {row: 1, col: 1})).toMatchObject({note: {text: `seed:${value}`}, commentThread: RANGE_MUTATION_THREAD});
    s.selectCell(targetId, target); const before = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    const after = s.snapshot(), base = after.workbook.cell(targetId, target), formula = after.workbook.cell(targetId, formulaTarget);
    expect(base).toMatchObject({format: {bgColor: "#fef3c7", bold: true}, note: {author: "Ada", text: `seed:${value}`}});
    if (cut) expect(base?.commentThread).toEqual(RANGE_MUTATION_THREAD); else expectCopiedCommentThread(base?.commentThread, RANGE_MUTATION_THREAD);
    expect(formula).toMatchObject({input: `=${coordToLabel(target)}*2`, hyperlink: {kind: "external", target: `https://example.test/${value}`, tooltip: "Seed link"}});
    expect(formula?.note).toBeUndefined(); expect(formula?.commentThread).toBeUndefined();
    expect(after.workbook.dataValidation(targetId, target)?.rule.condition).toMatchObject({kind: "list"});
    expect(getCellBorderStyle(after.workbook.sheet(targetId).borderEdges, target.row, target.col, "top")).toMatchObject({color: "#dc2626", lineStyle: "dashed", width: 2});
    expect(base?.note).not.toBe(payloadCell.note); expect(base?.commentThread).not.toBe(payloadCell.commentThread);
    expect(base?.commentThread?.persons[0]).not.toBe(payloadCell.commentThread.persons[0]); expect(base?.commentThread?.comments[0]?.mentions?.[0]).not.toBe(payloadCell.commentThread.comments[0].mentions[0]);
    if (cut) {
      expect(after.workbook.cell(sourceId, {row: 1, col: 1})).toBeUndefined();
      if (crossSheet) {
        expect(after.workbook.cell(sourceId, {row: 1, col: 2})).toBeUndefined();
        expect(after.workbook.cell(sourceId, {row: 1, col: 5})?.input).toBe(`='Target Data'!${coordToLabel(formulaTarget)}`);
      } else expect(after.workbook.cell(sourceId, {row: 1, col: 2})).toMatchObject({note: {author: "Ada"}, commentThread: RANGE_MUTATION_THREAD});
    } else expect(after.workbook.cell(sourceId, {row: 1, col: 1})).toMatchObject({note: {author: "Ada"}, commentThread: RANGE_MUTATION_THREAD});
    expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().history).toMatchObject({undoDepth: 0, redoDepth: 1});
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.snapshot().history).toMatchObject({undoDepth: 1, redoDepth: 0});
  } finally {s.dispose();}
});
