import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const create = () => createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
const source = "sheet-1", target = "sheet-2", a1 = {row: 0, col: 0}, d4 = {row: 3, col: 3};
async function reject(s: ReturnType<typeof create>, shift: "down" | "right", code?: string) {
  const before = s.snapshot(), capture = s.exportClipboardDocuments(), publications: unknown[] = [];
  const stop = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) publications.push(snapshot.workbook);});
  try {expect(await s.execute({kind: "session.insertCutCells", shift})).toMatchObject({status: "rejected", ...(code ? {code} : {})});} finally {stop();}
  const after = s.snapshot();
  expect(after).toEqual({...before, validationFeedback: after.validationFeedback}); expect(after.workbook).toBe(before.workbook);
  expect(after.clipboard).toBe(before.clipboard); expect(after.clipboard?.mode).toBe("cut");
  expect(after.clipboardOverlayVisible).toBe(before.clipboardOverlayVisible); expect(s.exportClipboardDocuments()).toEqual(capture);
  expect(publications).toEqual([]);
  if (code === "dataValidation") expect(after.validationFeedback).toMatchObject({kind: "error", issue: {sheetId: target, ...d4}});
  else expect(after.validationFeedback).toEqual(before.validationFeedback);
}
it.each(["down", "right"] as const)("rejects original stale %s cut without deleting newer source", async shift => {
  const s = create();
  try {
    await s.createSheet("Target"); await s.execute({kind: "cells.write", sheetId: target, writes: [{...d4, input: "target"}]});
    await s.execute({kind: "cells.write", sheetId: source, writes: [{...a1, input: "old source"}]});
    s.selectCell(source, a1); expect(s.cutSelection()).toMatchObject({status: "cut"});
    await s.execute({kind: "cells.write", sheetId: source, writes: [{...a1, input: "newer source"}]});
    s.selectCell(target, d4); await reject(s, shift, "staleCutSource");
    expect(s.snapshot().workbook.cell(source, a1)?.input).toBe("newer source"); expect(s.snapshot().workbook.cell(target, d4)?.input).toBe("target");
  } finally {s.dispose();}
});
it.each(["down", "right"] as const)("rejects original Blocked/Allowed %s cut without publication", async shift => {
  const s = create();
  try {
    await s.createSheet("Target"); await s.execute({kind: "cells.write", sheetId: target, writes: [{...d4, input: "target"}]});
    await s.execute({kind: "cells.write", sheetId: source, writes: [{...a1, input: "Blocked"}]});
    expect(await s.execute({kind: "dataValidation.create", sheetId: source, definition: {ranges: [{start: a1, end: a1}], condition: {kind: "list", source: {kind: "literal", values: ["Allowed"]}}, allowBlank: false, invalidBehavior: "reject"}})).toMatchObject({status: "committed"});
    s.selectCell(source, a1); expect(s.cutSelection()).toMatchObject({status: "cut"}); s.selectCell(target, d4);
    await reject(s, shift, "dataValidation"); expect(s.snapshot().workbook.cell(source, a1)?.input).toBe("Blocked"); expect(s.snapshot().workbook.cell(target, d4)?.input).toBe("target");
  } finally {s.dispose();}
});
it.each(["down", "right"] as const)("rejects original overlapping source in a same-sheet %s insertion lane", async shift => {
  const s = create(), from = shift === "down" ? {row: 5, col: 2} : {row: 2, col: 5}, to = {row: 2, col: 2};
  try {
    await s.execute({kind: "cells.write", sheetId: source, writes: [{...from, input: "overlapping source"}, {...to, input: "valuable target"}]});
    s.selectCell(source, from); expect(s.cutSelection()).toMatchObject({status: "cut"}); s.selectCell(source, to);
    await reject(s, shift); expect(s.snapshot().workbook.cell(source, from)?.input).toBe("overlapping source"); expect(s.snapshot().workbook.cell(source, to)?.input).toBe("valuable target");
  } finally {s.dispose();}
});
it.each(["down", "right"] as const)("allows original cross-sheet %s cut at identical D4 coordinates", async shift => {
  const s = create();
  try {
    await s.createSheet("Target"); await s.execute({kind: "cells.write", sheetId: source, writes: [{...d4, input: "cross-sheet source"}]});
    s.selectCell(source, d4); expect(s.cutSelection()).toMatchObject({status: "cut"}); s.selectCell(target, d4); const before = s.snapshot();
    expect(await s.execute({kind: "session.insertCutCells", shift})).toMatchObject({status: "committed"}); const after = s.snapshot();
    expect(after.workbook.cell(source, d4)).toBeUndefined(); expect(after.workbook.cell(target, d4)?.input).toBe("cross-sheet source");
    expect(after.clipboard).toBeNull(); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
