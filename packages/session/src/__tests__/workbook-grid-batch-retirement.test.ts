import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must not load the legacy workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use the current session");});
import {createWorkbookSession, getWorkbookCellReadModels} from "../runtime";

it("expands only the pasted worksheet and preserves dimensions and contents through history", async () => {
  const session = createWorkbookSession({rows: 2, cols: 2}, error => {throw error;});
  try {
    const owner = session.snapshot().activeSheetId;
    expect((await session.createSheet("Sibling")).status).toBe("committed");
    const sibling = session.snapshot().activeSheetId;
    session.activateSheet(owner); session.goTo("B2");
    const before = session.snapshot(), original = before.workbook.document();
    expect((await session.pasteText("B2\tC2\tD2\nB3\tC3\tD3")).status).toBe("committed");
    const pasted = session.snapshot();
    expect(pasted.workbook.sheet(owner)).toMatchObject({rows: 3, columns: 4});
    expect(pasted.workbook.sheet(sibling)).toMatchObject({rows: 2, columns: 2});
    expect(pasted.selection.ranges).toEqual([{start: {row: 1, col: 1}, end: {row: 2, col: 3}}]);
    expect(pasted.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(pasted.workbook.cell(owner, {row: 2, col: 3})?.input).toBe("D3");
    session.activateSheet(sibling);
    expect(session.snapshot().workbook.sheet(session.snapshot().activeSheetId)).toMatchObject({rows: 2, columns: 2});
    session.activateSheet(owner);
    expect(session.snapshot().workbook.sheet(session.snapshot().activeSheetId)).toMatchObject({rows: 3, columns: 4});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(original);
    expect(session.snapshot().workbook.sheet(owner)).toMatchObject({rows: 2, columns: 2});
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(pasted.workbook.document());
    expect(session.snapshot().workbook.cell(owner, {row: 2, col: 3})?.input).toBe("D3");
  } finally {session.dispose();}
});

it("updates selection flags and changed data while preserving captured batch reads", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    const sheetId = session.snapshot().activeSheetId;
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "A"}, {row: 0, col: 1, input: "B"}]});
    const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 2}};
    const captured = session.snapshot(), initial = getWorkbookCellReadModels(captured, bounds);
    expect(initial).toHaveLength(6);
    expect(initial[0]).toMatchObject({coord: {row: 0, col: 0}, isActive: true, isSelected: true});
    session.goTo("B1");
    const navigated = getWorkbookCellReadModels(session.snapshot(), bounds);
    expect(navigated[0]).toMatchObject({isActive: false, isSelected: false});
    expect(navigated[1]).toMatchObject({coord: {row: 0, col: 1}, isActive: true, isSelected: true});
    expect(navigated.map(model => model.cell)).toEqual(initial.map(model => model.cell));
    expect(getWorkbookCellReadModels(captured, bounds)).toBe(initial);
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "C"}]});
    expect(getWorkbookCellReadModels(session.snapshot(), bounds)[2].cell?.input).toBe("C");
    expect(getWorkbookCellReadModels(captured, bounds)[2].cell).toBeUndefined();
    expect(initial[0].isActive).toBe(true);
    expect(Object.isFrozen(initial)).toBe(true);
  } finally {session.dispose();}
});
