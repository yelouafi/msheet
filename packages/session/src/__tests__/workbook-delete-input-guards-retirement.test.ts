import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
const submissions = vi.hoisted(() => vi.fn());
vi.mock("@msheet/workbook-runtime", async importOriginal => {
  const actual = await importOriginal<typeof import("@msheet/workbook-runtime")>();
  return {...actual, createWorkbookRuntime: (...args: Parameters<typeof actual.createWorkbookRuntime>) => {
    const runtime = actual.createWorkbookRuntime(...args);
    return {...runtime, submit: (...input: Parameters<typeof runtime.submit>) => {
      submissions(...input);
      return runtime.submit(...input);
    }};
  }};
});
import {createWorkbookSession, type WorkbookSessionCommand} from "../runtime";

it.each(["diagonal", null, "revoked"] as const)("rejects original malformed deletion input %s without changing session or workbook", async input => {
  const session = createWorkbookSession({rows: 6, cols: 6}, error => {throw error;});
  const sheetId = "sheet-1";
  try {
    expect(await session.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "sentinel"}]})).toMatchObject({status: "committed"});
    session.selectCell(sheetId, {row: 2, col: 2});
    expect(session.copySelection()).toMatchObject({status: "copied"});
    const before = session.snapshot(), clipboard = session.exportClipboardDocuments();
    const revoked = Proxy.revocable({kind: "session.shiftSelectionCells", axis: "row", operation: "delete"}, {});
    revoked.revoke();
    const command = input === "revoked" ? revoked.proxy : {kind: "session.shiftSelectionCells", axis: input, operation: "delete"};
    const publications = vi.fn();
    const stop = session.subscribe(publications);
    submissions.mockClear();
    try {
      expect(await session.execute(command as WorkbookSessionCommand)).toMatchObject({status: "rejected", code: input === "revoked" ? "invalidCommand" : "invalidSelectionCellShift"});
      expect(submissions).not.toHaveBeenCalled();
      const after = session.snapshot();
      expect(after.workbook).toBe(before.workbook);
      expect(after.workbook.document()).toEqual(before.workbook.document());
      expect(after.workbook.revision).toBe(before.workbook.revision);
      expect(after.history).toEqual(before.history);
      expect(after.selection).toEqual(before.selection);
      expect(after.clipboard).toBe(before.clipboard);
      expect(after.clipboardOverlayVisible).toBe(true);
      expect(session.exportClipboardDocuments()).toEqual(clipboard);
      if (input === "revoked") expect(publications).not.toHaveBeenCalled();
      else {
        expect(publications.mock.calls).toEqual([]);
        // lint-tests-disable vacuous-every: a rejected command publishes nothing; emptiness is pinned by toEqual([]) above, the snapshot check guards any future publication
        expect(publications.mock.calls.every(([snapshot]) => snapshot.workbook === before.workbook)).toBe(true);
      }
    } finally {stop();}
  } finally {session.dispose();}
});
