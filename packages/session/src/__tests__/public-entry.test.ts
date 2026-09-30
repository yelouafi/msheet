import {expect, it, vi} from "vitest";

vi.mock("@msheet/workbook", () => {
  throw new Error("The public session entry must not initialize the legacy workbook.");
});

import {createWorkbookSession, normalizeSpreadsheetPasteSpecialOptions} from "@msheet/session";

it("loads the public session and paste-special options without the legacy workbook", async () => {
  const session = createWorkbookSession({}, () => {});
  try {
    expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}]})).status).toBe("committed");
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
    expect(normalizeSpreadsheetPasteSpecialOptions({mode: "column-width", operation: "add", skipBlanks: true, transpose: true}))
      .toEqual({mode: "column-width", operation: "none", skipBlanks: false, transpose: false});
  } finally {
    session.dispose();
  }
});
