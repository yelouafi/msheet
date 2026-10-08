import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookFormulaBarReadModel} from "../workbook-formula-bar";
it("keeps literal formula-like text unchanged when opening and committing the editor", async () => {
  const session = createWorkbookSession({}, () => {});
  try {
    await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=North", interpretation: "text"}]});
    const before = session.snapshot().workbook.document();
    expect(getWorkbookFormulaBarReadModel(session.snapshot()).input).toBe("'=North");
    session.beginEdit(); expect(session.snapshot().editing?.input).toBe("'=North");
    await session.commitEdit();
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe("=North");
  } finally {session.dispose();}
});
