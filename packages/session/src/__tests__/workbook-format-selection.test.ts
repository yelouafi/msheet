import { expect, it } from "vitest";
import { createSelection } from "@msheet/core/selection";
import { createWorkbookSession } from "../workbook-session";

it("owns formatting intent for the submitted selection despite newer navigation and input mutation", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.select("sheet-1", createSelection({row: 2, col: 1}));
  const format = {bold: true};
  const pending = session.formatSelection(format);
  format.bold = false;
  session.select("sheet-1", createSelection({row: 5, col: 1}));
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 2, col: 1})?.format?.bold).toBe(true);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 5, col: 1})).toBeUndefined();
  expect(session.snapshot().selection.activeCell).toEqual({row: 5, col: 1});
  await session.undo();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 2, col: 1})).toBeUndefined();
  await session.redo();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 2, col: 1})?.format?.bold).toBe(true);
  expect((await session.execute({kind: "session.formatSelection", format: {italic: true}})).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 5, col: 1})?.format?.italic).toBe(true);
  session.dispose();
});
