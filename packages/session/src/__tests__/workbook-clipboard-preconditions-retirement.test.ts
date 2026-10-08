import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const sheetId = "sheet-1";
const create = () => createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
it("rejects the original stale cut without deleting newer source or changing history", async () => {
  const s = create();
  try {
    await s.pasteText("old"); s.goTo("A1"); s.cutSelection();
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "new"}]}); s.goTo("C3");
    const before = s.snapshot(), changes: unknown[] = [];
    const unsubscribe = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) changes.push(snapshot.workbook);});
    try {expect(await s.pasteClipboard()).toMatchObject({status: "rejected", code: "staleCutSource"});} finally {unsubscribe();}
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    expect(s.snapshot().clipboard).toBe(before.clipboard); expect(s.snapshot().selection).toEqual(before.selection);
    expect(s.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("new");
    expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 2})).toBeUndefined(); expect(changes).toEqual([]);
  } finally {s.dispose();}
});
it("completes the original rich self cut without document or history churn", async () => {
  const s = create();
  try {
    await s.pasteText("kept");
    await s.execute({kind: "cells.borders", sheetId, writes: [{row: 0, col: 0, side: "top", style: {color: "#123456", lineStyle: "solid", width: 1}}]});
    const ranges = [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}];
    await s.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges, condition: {type: "text", operator: "contains", value: "kept"}, format: {bgColor: "#abcdef"}}});
    await s.execute({kind: "dataValidation.create", sheetId, definition: {ranges, condition: {kind: "list", source: {kind: "literal", values: ["kept"]}}, allowBlank: true, invalidBehavior: "reject"}});
    s.goTo("A1"); s.cutSelection(); const before = s.snapshot(), changes: unknown[] = [];
    const unsubscribe = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) changes.push(snapshot.workbook);});
    try {expect(await s.pasteClipboard()).toMatchObject({status: "unchanged"});} finally {unsubscribe();}
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(s.snapshot().history).toEqual(before.history); expect(s.snapshot().clipboard).toBeNull(); expect(changes).toEqual([]);
  } finally {s.dispose();}
});
