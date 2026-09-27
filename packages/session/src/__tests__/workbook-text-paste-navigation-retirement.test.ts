import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
it.each([false, true])("keeps a scheduled paste bound to its original sheet after navigation, with explicit cancellation: %s", async cancel => {
  let release!: () => void, paused = false;
  const schedule = vi.fn(() => paused ? Promise.resolve() : (paused = true, new Promise<void>(resolve => {release = resolve;})));
  const s = createWorkbookSession({rows: 500, cols: 2, preparationScheduler: schedule}, error => {throw error;});
  try {
    await s.createSheet("Other"); const other = s.snapshot().activeSheetId;
    s.activateSheet("sheet-1"); s.clearHistory(); const before = s.snapshot();
    const publications: unknown[] = [];
    s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) publications.push(snapshot.workbook);});
    // Original A fixture plus enough rows to exercise real cooperative preparation.
    const pending = s.pasteText(["A", ...Array.from({length: 399}, (_, i) => String(i + 1))].join("\n"));
    await vi.waitFor(() => expect(schedule).toHaveBeenCalledOnce());
    s.activateSheet(other); s.goTo("B2");
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history.undoDepth).toBe(0); expect(publications).toEqual([]);
    if (cancel) {
      expect(s.cancelPendingCommands()).toBe(true);
      expect(await pending).toMatchObject({status: "rejected", code: "canceled"});
      release(); await new Promise(resolve => setTimeout(resolve, 0));
      expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history.undoDepth).toBe(0); expect(publications).toEqual([]);
      expect(s.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
    } else {
      release(); expect(await pending).toMatchObject({status: "committed"});
      const after = s.snapshot();
      expect(after.workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("A");
      for (let row = 1; row < 400; row++) expect(after.workbook.cell("sheet-1", {row, col: 0})?.value).toEqual({kind: "number", value: row});
      expect(new Set(publications).size).toBe(1); expect(after.history.undoDepth).toBe(1);
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
      await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    }
    expect(s.snapshot().activeSheetId).toBe(other);
    expect(s.snapshot().selection.activeCell).toEqual({row: 1, col: 1});
    expect(s.snapshot().workbook.document().sheets[other].cells).toEqual(before.workbook.document().sheets[other].cells);
    expect(s.snapshot().workbook.cell(other, {row: 0, col: 0})).toBeUndefined();
    expect(s.snapshot().workbook.cell(other, {row: 1, col: 1})).toBeUndefined();
  } finally {release?.(); s.dispose();}
});
