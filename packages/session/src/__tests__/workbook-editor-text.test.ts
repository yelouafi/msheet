import { expect, it, vi } from "vitest";
import { createWorkbookSession } from "../workbook-session";
it("replaces the selected UTF-16 span and publishes text/caret together without workbook history", () => {
  const session = createWorkbookSession({}, () => {});
  session.beginEdit("A😀B"); const original = session.snapshot();
  expect(original.editing).toMatchObject({selectionStart: 4, selectionEnd: 4});
  session.setEditSelection(1, 3); const observer = vi.fn(); session.subscribe(observer);
  session.insertEditText("\n");
  expect(session.snapshot().editing).toMatchObject({input: "A\nB", selectionStart: 2, selectionEnd: 2});
  expect(observer).toHaveBeenCalledTimes(1);
  expect(session.snapshot().workbook).toBe(original.workbook); expect(session.snapshot().history).toBe(original.history);
  expect(original.editing?.input).toBe("A😀B");
  session.dispose();
});
it("normalizes reversed/clipped offsets and rejects invalid offsets before changing the draft", () => {
  const session = createWorkbookSession({}, () => {}); session.beginEdit("abcdef");
  session.setEditSelection(99, -5);
  expect(session.snapshot().editing).toMatchObject({selectionStart: 0, selectionEnd: 6});
  const before = session.snapshot();
  expect(() => session.setEditSelection(NaN, 2)).toThrow("integer");
  expect(() => session.setEditInput("replace", 1.5, 2)).toThrow("integer");
  expect(session.snapshot()).toBe(before);
  session.setEditInput("new", 1, 2);
  expect(session.snapshot().editing).toMatchObject({input: "new", selectionStart: 1, selectionEnd: 2});
  session.dispose();
});
it("ignores caret-only reports during commit and preserves newer inserted text", async () => {
  const session = createWorkbookSession({}, () => {}); session.beginEdit("12");
  const first = session.commitEdit();
  session.setEditSelection(0, 0);
  expect((await first)?.status).toBe("committed"); expect(session.snapshot().editing).toBeNull();
  session.beginEdit("34"); const pending = session.commitEditAndNavigate("down");
  session.insertEditText("5"); await pending;
  expect(session.snapshot().editing).toMatchObject({input: "345", status: "editing", selectionStart: 3, selectionEnd: 3});
  expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
  session.dispose();
});
it("does not publish identical caret reports and retains rejected edit offsets", async () => {
  const session = createWorkbookSession({}, () => {}); session.beginEdit("draft"); session.setEditSelection(1, 3);
  const before = session.snapshot(); session.setEditSelection(1, 3); expect(session.snapshot()).toBe(before);
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "external"}]});
  expect((await session.commitEdit())?.status).toBe("rejected");
  expect(session.snapshot().editing).toMatchObject({input: "draft", selectionStart: 1, selectionEnd: 3});
  session.dispose(); expect(() => session.insertEditText("x")).toThrow("disposed");
});

it("reopens localized formula text and commits it without adding a spurious undo step", async () => {
  const { FORMULA_FUNCTION_PACK } = await import("@msheet/formula-pack-aggregates");
  const session = createWorkbookSession({formulaFunctionPacks: [FORMULA_FUNCTION_PACK]}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=SUM(1.5,2)"}]});
  await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ",", thousandsSeparator: " "}});
  const before = session.snapshot(); session.beginEdit();
  expect(session.snapshot().editing).toMatchObject({input: "=SOMME(1,5;2)", selectionStart: 13, selectionEnd: 13});
  expect((await session.commitEdit())?.status).toBe("unchanged");
  expect(session.snapshot().history).toBe(before.history); expect(session.snapshot().workbook).toBe(before.workbook);
  session.beginEdit("replacement"); expect(session.snapshot().editing?.input).toBe("replacement");
  session.dispose();
});
