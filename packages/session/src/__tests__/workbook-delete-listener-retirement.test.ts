import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
const hooks = vi.hoisted(() => ({enabled: false, first: undefined as (() => void) | undefined, later: undefined as (() => void) | undefined}));
// Inject real workbook subscribers at creation without exposing runtime mutation
// authority through the production session API.
vi.mock("@msheet/workbook-runtime", async importOriginal => {
  const actual = await importOriginal<typeof import("@msheet/workbook-runtime")>();
  return {...actual, createWorkbookRuntime: (...args: Parameters<typeof actual.createWorkbookRuntime>) => {
    const runtime = actual.createWorkbookRuntime(...args);
    runtime.subscribe(() => {if (hooks.enabled) hooks.first?.();});
    runtime.subscribe(() => {if (hooks.enabled) hooks.later?.();});
    return runtime;
  }};
});
import {createWorkbookSession} from "../runtime";
it.each(["up", "left"] as const)("finalizes original delete shift %s despite an earlier workbook subscriber failure", async shift => {
  const report = vi.fn(), s = createWorkbookSession({rows: 8, cols: 8}, report), sheetId = "sheet-1";
  const source = shift === "up" ? {row: 3, col: 2} : {row: 2, col: 3};
  try {
    await s.execute({kind: "cells.write", sheetId, writes: [{...source, input: "shifted"}]});
    await s.clearHistory(); s.selectCell(sheetId, source); expect(s.copySelection()).toMatchObject({status: "copied"});
    s.selectCell(sheetId, {row: 2, col: 2}); const before = s.snapshot(), exported = s.exportClipboardDocuments();
    const first = vi.fn(() => {throw Error("listener failed");}), later = vi.fn();
    hooks.first = first; hooks.later = later; hooks.enabled = true;
    const documents: unknown[] = []; let last = before.workbook;
    const stop = s.subscribe(snapshot => {if (snapshot.workbook !== last) {last = snapshot.workbook; documents.push(last.document());}});
    try {
      expect(await s.execute({kind: "session.shiftSelectionCells", axis: shift === "up" ? "row" : "column", operation: "delete"})).toMatchObject({status: "committed"});
      const after = s.snapshot();
      expect(after.workbook.cell(sheetId, {row: 2, col: 2})?.input).toBe("shifted");
      expect(after.workbook.revision).toBe(before.workbook.revision + 1);
      expect(first).toHaveBeenCalledOnce(); expect(later).toHaveBeenCalledOnce();
      expect(report).toHaveBeenCalledOnce(); expect(report.mock.calls[0][0]).toEqual(Error("listener failed"));
      expect(documents).toEqual([after.workbook.document()]);
      expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
      expect(after.clipboard).toBe(before.clipboard); expect(after.clipboard?.mode).toBe("copy"); expect(after.clipboardOverlayVisible).toBe(false);
      expect(s.exportClipboardDocuments()).toEqual(exported);
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
      await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
      expect(first).toHaveBeenCalledTimes(3); expect(later).toHaveBeenCalledTimes(3); expect(report).toHaveBeenCalledTimes(3);
    } finally {stop();}
  } finally {hooks.enabled = false; hooks.first = undefined; hooks.later = undefined; s.dispose();}
});
