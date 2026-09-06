import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
import { executeWorkbookGoToCommand } from "../workbook-go-to-command";
it("routes every supported navigation descriptor and returns only its semantic outcome", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), sheetId = session.snapshot().activeSheetId;
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "1"}]});
  expect(executeWorkbookGoToCommand(session, {kind: "goTo", target: "C3"})).toEqual({ok: true});
  for (const specialKind of ["currentRegion", "lastCell", "visibleCellsOnly", "constants"] as const)
    expect(executeWorkbookGoToCommand(session, {kind: "goToSpecial", specialKind})).toEqual({ok: true});
  expect(executeWorkbookGoToCommand(session, {kind: "goToSpecial", specialKind: "constants", options: {valueTypes: ["text"]}}))
    .toEqual({ok: false, code: "noMatchingCells"});
  expect(executeWorkbookGoToCommand(session, {kind: "goTo", target: "missing"})).toEqual({ok: false, code: "unknownName"});
  session.dispose();
});
