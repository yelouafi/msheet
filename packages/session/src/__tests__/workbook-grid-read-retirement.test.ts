import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must not load the legacy workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use the current session");});
import {createWorkbookSession, getWorkbookCellReadModel} from "../runtime";
const make = () => createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
const sheetId = "sheet-1", cell = {row: 0, col: 0};
it("exposes the captured workbook's display settings", async () => {
  const session = make();
  try {
    const settings = {locale: "fr-FR", functionLanguage: "fr" as const, dateOrderPreference: "dmy" as const, decimalSeparator: ",", thousandsSeparator: " "};
    expect((await session.execute({kind: "workbook.setSettings", settings})).status).toBe("committed");
    expect(session.snapshot().workbook.settings).toMatchObject(settings);
  } finally {session.dispose();}
});
it("exposes the active worksheet dimensions", () => {
  const session = make();
  try {expect(session.snapshot().workbook.sheet(sheetId)).toMatchObject({rows: 20, columns: 10});}
  finally {session.dispose();}
});
it("provides formatted display, alignment and color through the current cell read model", async () => {
  const session = make();
  try {
    await session.pasteText("42");
    expect((await session.formatSelection({textColor: "#123456"})).status).toBe("committed");
    expect(getWorkbookCellReadModel(session.snapshot(), cell)).toMatchObject({display: {text: "42"}, textAlign: "right", textColor: "#123456"});
  } finally {session.dispose();}
});
it("keeps captured cell and merge reads stable while exposing later changes", async () => {
  const session = make();
  try {
    await session.pasteText("12");
    const captured = session.snapshot(), first = getWorkbookCellReadModel(captured, cell);
    expect(getWorkbookCellReadModel(captured, cell)).toEqual(first);
    expect(first.cell?.input).toBe("12");
    expect(Object.isFrozen(first)).toBe(true);
    expect(Object.isFrozen(first.cell)).toBe(true);
    await session.pasteText("13");
    const changed = getWorkbookCellReadModel(session.snapshot(), cell);
    expect(changed.cell).not.toBe(first.cell);
    expect(changed.cell?.input).toBe("13");
    expect(getWorkbookCellReadModel(captured, cell)).toEqual(first);
    expect(first.cell?.input).toBe("12");
    const anchor = {row: 1, col: 1}, before = session.snapshot(), unmerged = getWorkbookCellReadModel(before, anchor);
    expect(getWorkbookCellReadModel(before, anchor)).toEqual(unmerged);
    expect(unmerged.isMerged).toBe(false);
    expect((await session.execute({kind: "cells.merge", sheetId, range: {start: anchor, end: {row: 1, col: 2}}, mode: "all", coveredContent: "reject"})).status).toBe("committed");
    const merged = getWorkbookCellReadModel(session.snapshot(), anchor);
    expect(merged).not.toEqual(unmerged);
    expect(merged.bounds).toEqual({topLeft: anchor, bottomRight: {row: 1, col: 2}});
    expect(merged.isMerged).toBe(true);
    expect(getWorkbookCellReadModel(before, anchor)).toEqual(unmerged);
  } finally {session.dispose();}
});
