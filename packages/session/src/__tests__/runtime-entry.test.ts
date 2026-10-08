import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw new Error("Replacement session must not initialize the legacy workbook.");});
import {createWorkbookSession, getWorkbookCellReadModel, getWorkbookObjectDuplicationReadModel, normalizeSpreadsheetPasteSpecialOptions} from "@msheet/session/runtime";

it("loads the replacement and shared presentation without the legacy workbook", async () => {
  const session = createWorkbookSession({}, () => {});
  expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}]})).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
  expect(typeof getWorkbookCellReadModel).toBe("function");
  expect(typeof getWorkbookObjectDuplicationReadModel).toBe("function");
  expect(normalizeSpreadsheetPasteSpecialOptions({mode: "column-width", operation: "add", skipBlanks: true, transpose: true}))
    .toEqual({mode: "column-width", operation: "none", skipBlanks: false, transpose: false});
  session.dispose();
});
