import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
import {parseTSV} from "../clipboard-text";
const sheetId = "sheet-1";
it("interprets the original quoted text, percent, boolean, formula and date fields", async () => {
  const s = createWorkbookSession({}, error => {throw error;});
  try {
    const text = 'hello\t25%\tTRUE\t=SUM(A1:C1)\n"line\ncontent"\t1/2/2024';
    expect(parseTSV(text).map(row => row.length)).toEqual([4, 2]);
    expect(await s.pasteText(text)).toMatchObject({status: "committed"});
    const cell = (row: number, col: number) => s.snapshot().workbook.cell(sheetId, {row, col});
    expect(cell(0, 0)?.value).toBe("hello");
    expect(cell(0, 1)?.value).toEqual({kind: "number", value: 0.25});
    expect(cell(0, 2)?.value).toBe(true);
    expect(cell(0, 3)?.input).toBe("=SUM(A1:C1)");
    expect(cell(1, 0)?.input).toBe("line\ncontent");
    expect(cell(1, 1)?.value).toEqual({kind: "number", value: 45293});
    expect(cell(1, 2)).toBeUndefined(); expect(cell(1, 3)).toBeUndefined();
  } finally {s.dispose();}
});
it("preserves the original repeated North/percent/blank transport fields", async () => {
  const s = createWorkbookSession({}, error => {throw error;});
  try {
    const text = "North\tNorth\t25%\nNorth\t25%\t";
    expect(parseTSV(text).flat()).toEqual(["North", "North", "25%", "North", "25%", ""]);
    expect(await s.pasteText(text)).toMatchObject({status: "committed"});
    for (const [row, col] of [[0, 0], [0, 1], [1, 0]]) expect(s.snapshot().workbook.cell(sheetId, {row, col})?.value).toBe("North");
    for (const [row, col] of [[0, 2], [1, 1]]) expect(s.snapshot().workbook.cell(sheetId, {row, col})?.value).toEqual({kind: "number", value: 0.25});
    expect(s.snapshot().workbook.cell(sheetId, {row: 1, col: 2})).toBeUndefined();
  } finally {s.dispose();}
});
it.each([false, true])("keeps scheduled paste atomic with original A/B/C fields and captured destination (navigate: %s)", async navigate => {
  let release!: () => void;
  let first = true;
  const schedule = vi.fn(() => first ? (first = false, new Promise<void>(resolve => {release = resolve;})) : Promise.resolve());
  const s = createWorkbookSession({rows: 500, cols: 6, preparationScheduler: schedule}, error => {throw error;});
  try {
    const before = s.snapshot(); const publications: unknown[] = [];
    s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) publications.push(snapshot.workbook);});
    // Retain the original first-row fixture; extra rows exercise the real scheduler threshold.
    const text = [navigate ? "A\tB" : "A\tB\tC", ...Array.from({length: 399}, (_, i) => String(i + 1))].join("\n");
    const pending = s.pasteText(text);
    await vi.waitFor(() => expect(schedule).toHaveBeenCalledOnce());
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history.undoDepth).toBe(0); expect(publications).toEqual([]);
    if (navigate) s.goTo("F6");
    release(); expect(await pending).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(after.workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("A");
    expect(after.workbook.cell(sheetId, {row: 0, col: 1})?.input).toBe("B");
    if (!navigate) expect(after.workbook.cell(sheetId, {row: 0, col: 2})?.input).toBe("C");
    for (let row = 1; row < 400; row++) expect(after.workbook.cell(sheetId, {row, col: 0})?.value).toEqual({kind: "number", value: row});
    expect(after.workbook.cell(sheetId, {row: 5, col: 5})).toBeUndefined();
    if (navigate) expect(after.selection.activeCell).toEqual({row: 5, col: 5});
    expect(new Set(publications).size).toBe(1); expect(after.history.undoDepth).toBe(1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {release?.(); s.dispose();}
});
