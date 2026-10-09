import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
it.each(["silent", "throwing", "recording"] as const)("finalizes original cut and exact history despite a failed subscriber with %s reporting", async reporting => {
  const log = vi.spyOn(console, "error").mockImplementation(() => {throw Error("Host logging unavailable");});
  const reporter = vi.fn((_error: unknown) => {if (reporting === "throwing") throw Error("Reporter failed");});
  const s = createWorkbookSession({rows: 10, cols: 10}, reporting === "silent" ? () => {} : reporter);
  try {
    await s.pasteText("source"); await s.clearHistory(); s.goTo("A1"); s.cutSelection(); s.goTo("C3");
    const before = s.snapshot();
    const first = vi.fn(() => {throw Error("Subscriber failed");});
    const later = vi.fn(); const stopFirst = s.subscribe(first), stopLater = s.subscribe(later);
    try {
      expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
      const after = s.snapshot();
      expect(after.workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
      expect(after.workbook.cell("sheet-1", {row: 2, col: 2})?.input).toBe("source");
      expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
      expect(after.clipboard).toBeNull(); expect(after.clipboardOverlayVisible).toBe(false);
      expect(first).toHaveBeenCalled(); expect(later).toHaveBeenCalledTimes(first.mock.calls.length);
      expect(reporter).toHaveBeenCalledTimes(reporting === "silent" ? 0 : first.mock.calls.length);
      if (reporting !== "silent") expect(reporter.mock.calls).toHaveLength(1);
      if (reporting !== "silent") expect(reporter.mock.calls.every(([error]) => error instanceof Error && error.message === "Subscriber failed")).toBe(true);
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(s.snapshot().history).toMatchObject({undoDepth: 0, redoDepth: 1});
      await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
      expect(s.snapshot().history).toMatchObject({undoDepth: 1, redoDepth: 0});
      expect(later).toHaveBeenCalledTimes(first.mock.calls.length);
      expect(reporter).toHaveBeenCalledTimes(reporting === "silent" ? 0 : first.mock.calls.length);
      expect(log).not.toHaveBeenCalled();
    } finally {stopFirst(); stopLater();}
  } finally {s.dispose(); log.mockRestore();}
});
