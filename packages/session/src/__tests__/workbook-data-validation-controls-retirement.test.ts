import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must not load the legacy workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use the current session");});
import {createWorkbookSession, createWorkbookDataValidationEditor, getWorkbookCheckboxReadModel, getWorkbookValidationControlReadModel} from "../runtime";
const sheetId = "sheet-1";
it("authors and toggles checkbox values with history and rejects invalid and formula cells", async () => {
  const session = createWorkbookSession({rows: 10, cols: 6}, error => {throw error;});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 1, input: "=TRUE"}]});
    session.goTo("B2:B4");
    expect(await createWorkbookDataValidationEditor(session).dispatchCommand({kind: "applyCheckboxRule", allowBlank: true, invalidBehavior: "allow"})).toEqual({ok: true, changed: true});
    const read = (row: number) => getWorkbookCheckboxReadModel(session.snapshot().workbook, sheetId, {row, col: 1})!;
    expect(read(1)).toMatchObject({state: "blank", value: null, toggleCommand: {kind: "session.toggleCheckbox", sheetId, coord: {row: 1, col: 1}}});
    const before = session.snapshot().workbook.document();
    expect((await session.execute(read(1).toggleCommand)).status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.value).toBe(true);
    expect(read(1).state).toBe("checked");
    const checked = session.snapshot().workbook.document();
    await session.undo(); expect(read(1).state).toBe("blank"); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(read(1).state).toBe("checked"); expect(session.snapshot().workbook.document()).toEqual(checked);
    expect((await session.execute(read(1).toggleCommand)).status).toBe("committed"); expect(read(1).state).toBe("unchecked");
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "invalid"}]});
    expect(read(2).state).toBe("invalid");
    expect(read(3)).toMatchObject({input: "=TRUE", state: "invalid", value: null});
    for (const row of [2, 3]) {
      const snapshot = session.snapshot();
      expect((await session.execute(read(row).toggleCommand)).status).toBe("rejected");
      expect(session.snapshot().workbook).toBe(snapshot.workbook);
      expect(session.snapshot().history).toEqual(snapshot.history);
    }
  } finally {session.dispose();}
});

it("parses source ranges and exposes live range and named-range dropdowns with history", async () => {
  const session = createWorkbookSession({rows: 12, cols: 8}, error => {throw error;});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "Open"}, {row: 1, col: 4, input: "Closed"}]});
    session.goTo("A4");
    const editor = createWorkbookDataValidationEditor(session);
    const range = {start: {row: 0, col: 4}, end: {row: 1, col: 4}};
    expect(editor.parseRangeText(sheetId, "E1:E2")).toEqual(range);
    expect(await editor.dispatchCommand({kind: "applyListRule", source: {kind: "range", sheetId, range}})).toEqual({ok: true, changed: true});
    const read = () => getWorkbookValidationControlReadModel(session.snapshot())!;
    expect(read().options).toMatchObject([{value: "Open"}, {value: "Closed"}]);
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(editor.read()?.activeRule).toBeNull();
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
    expect(editor.read()?.activeRule?.condition).toMatchObject({kind: "list", source: {kind: "range", sheetId, range}});
    expect((await session.execute({kind: "name.setRange", name: "Statuses", sheetId, ...range})).status).toBe("committed");
    session.goTo("A5");
    expect(await createWorkbookDataValidationEditor(session).dispatchCommand({kind: "applyListRule", source: {kind: "namedRange", name: "Statuses"}})).toEqual({ok: true, changed: true});
    const previous = read();
    expect(previous.options).toMatchObject([{value: "Open"}, {value: "Closed"}]);
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "In progress"}]});
    expect(read().options[0]?.value).toBe("In progress");
    expect(previous.options[0]?.value).toBe("Open");
    session.goTo("A4"); expect(read().options[0]?.value).toBe("In progress");
  } finally {session.dispose();}
});
