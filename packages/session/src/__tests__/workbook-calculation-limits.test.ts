import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookSession, type WorkbookSessionSnapshot} from "../workbook-session";
import {getWorkbookCellReadModel} from "../workbook-cell-read-model";

it("commits an over-limit cell edit, publishes #CALC! without feedback, and restores displays through undo and redo", async () => {
  const errors: unknown[] = [];
  const session = createWorkbookSession({rows: 30, cols: 4, formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
    calculationLimits: {maxCellReads: 5}}, error => errors.push(error));
  const cell = {row: 0, col: 1};
  const write = (input: string) => ({kind: "cells.write" as const, sheetId: "sheet-1", writes: [{...cell, input}]});
  // A1:A20 hold values: blank rows past a tall read's used extent cost nothing.
  const data = Array.from({length: 20}, (_, row) => ({row, col: 0, input: "1"}));
  try {
    expect((await session.execute({...write("7"), writes: [...data, {...cell, input: "7"}]})).status).toBe("committed");
    expect(getWorkbookCellReadModel(session.snapshot(), cell).display.text).toBe("7");
    const published: WorkbookSessionSnapshot[] = [];
    session.subscribe(snapshot => published.push(snapshot));
    expect((await session.execute(write("=SUM(A1:A20)"))).status).toBe("committed");
    expect(published).toHaveLength(1);
    expect(session.snapshot()).toBe(published[0]);
    expect(getWorkbookCellReadModel(published[0], cell).display.text).toBe("#CALC!");
    expect(published[0].history).toEqual({undoDepth: 2, redoDepth: 0});
    expect(published[0].validationFeedback).toBeNull();
    expect(published[0].sheetCommandFeedback).toBeNull();
    expect(published[0].editing).toBeNull();
    expect((await session.undo())?.status).toBe("committed");
    expect(published).toHaveLength(2);
    expect(getWorkbookCellReadModel(published[1], cell).display.text).toBe("7");
    expect(published[1].history).toEqual({undoDepth: 1, redoDepth: 1});
    expect((await session.redo())?.status).toBe("committed");
    expect(published).toHaveLength(3);
    expect(session.snapshot()).toBe(published[2]);
    expect(getWorkbookCellReadModel(published[2], cell).display.text).toBe("#CALC!");
    expect(published[2].history).toEqual({undoDepth: 2, redoDepth: 0});
    expect(published.map(snapshot => snapshot.validationFeedback)).toEqual([null, null, null]);
    expect(errors).toEqual([]);
  } finally {session.dispose();}
});

it("completes an over-limit editor commit, closes the draft without rejection feedback, and restores displays through undo and redo", async () => {
  const errors: unknown[] = [];
  const session = createWorkbookSession({rows: 30, cols: 4, formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
    calculationLimits: {maxCellReads: 5}}, error => errors.push(error));
  const cell = {row: 0, col: 1};
  try {
    const data = Array.from({length: 20}, (_, row) => ({row, col: 0, input: "1"}));
    expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [...data, {...cell, input: "7"}]})).status).toBe("committed");
    await session.selectCell("sheet-1", cell);
    expect(session.snapshot().selection.activeCell).toEqual(cell);
    session.beginEdit();
    session.setEditInput("=SUM(A1:A20)");
    expect(session.snapshot().editing).toMatchObject({sheetId: "sheet-1", cell, input: "=SUM(A1:A20)", status: "editing"});
    const published: WorkbookSessionSnapshot[] = [];
    session.subscribe(snapshot => published.push(snapshot));
    expect((await session.commitEdit())?.status).toBe("committed");
    expect(published).toHaveLength(2);
    expect(session.snapshot()).toBe(published[1]);
    expect(published[0].editing?.status).toBe("committing");
    expect(getWorkbookCellReadModel(published[1], cell).display.text).toBe("#CALC!");
    expect(published[1].workbook.cell("sheet-1", cell)?.input).toBe("=SUM(A1:A20)");
    expect(published[1].editing).toBeNull();
    expect(published[1].validationFeedback).toBeNull();
    expect(published[1].sheetCommandFeedback).toBeNull();
    expect(published[1].history).toEqual({undoDepth: 2, redoDepth: 0});
    expect((await session.undo())?.status).toBe("committed");
    expect(published).toHaveLength(3);
    expect(getWorkbookCellReadModel(published[2], cell).display.text).toBe("7");
    expect(published[2].history).toEqual({undoDepth: 1, redoDepth: 1});
    expect((await session.redo())?.status).toBe("committed");
    expect(published).toHaveLength(4);
    expect(session.snapshot()).toBe(published[3]);
    expect(getWorkbookCellReadModel(published[3], cell).display.text).toBe("#CALC!");
    expect(published[3].history).toEqual({undoDepth: 2, redoDepth: 0});
    expect(published.slice(1).map(snapshot => snapshot.editing)).toEqual([null, null, null]);
    expect(published.map(snapshot => snapshot.validationFeedback)).toEqual([null, null, null, null]);
    expect(published.map(snapshot => snapshot.sheetCommandFeedback)).toEqual([null, null, null, null]);
    expect(errors).toEqual([]);
  } finally {session.dispose();}
});
