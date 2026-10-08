import {afterEach, beforeEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("@msheet/session", () => {throw Error("Use current session entry");});
import {loadWorkbookSession, type WorkbookSessionCommand} from "@msheet/session/runtime";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";
// Independent reference execution must share the same evaluation inputs so
// the comparison retains every canonical document field.
beforeEach(() => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date("2026-08-22T15:00:00.000Z"));
  vi.spyOn(Math, "random").mockReturnValue(0.5);
});
afterEach(() => {vi.useRealTimers(); vi.restoreAllMocks();});
it.each((["changes", "throws"] as const).flatMap(behavior => [false, true].map(accessorAtSubmission => ({behavior, accessorAtSubmission}))))("owns deletion input when kind $behavior (initial accessor: $accessorAtSubmission)", async ({behavior, accessorAtSubmission}) => {
  let saved: string | null = null;
  const report = vi.fn(), backend = {load: async () => saved, save: vi.fn(async (raw: string) => {saved = raw;})};
  const owner = await openPersistedWorkbookSession({backend, runtime: {rows: 6, cols: 6}, onError: report, onState: () => {}}), s = owner.session, sheetId = "sheet-1";
  try {
    expect(await s.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "clipboard sentinel"}, {row: 1, col: 1, input: "remove"}, {row: 2, col: 1, input: "shifted"}, {row: 1, col: 3, input: "row sentinel"}, {row: 2, col: 3, input: "wrong row source"}]})).toMatchObject({status: "committed"});
    await s.clearHistory(); s.selectCell(sheetId, {row: 0, col: 0}); s.copySelection(); s.selectCell(sheetId, {row: 1, col: 1});
    await owner.flush(); backend.save.mockClear();
    const before = s.snapshot(), clipboard = s.exportClipboardDocuments();
    const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(before.workbook.document())), {}, error => {throw error;});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    let expected;
    try {
      expect(await loaded.session.execute({kind: "range.shiftCells", sheetId, range: before.selection.ranges[0]!, axis: "row", operation: "delete"})).toMatchObject({status: "committed"});
      expected = loaded.session.snapshot().workbook.document();
    } finally {loaded.session.dispose();}
    let observed = before.workbook; const revisions: number[] = [];
    const stop = s.subscribe(snapshot => {if (snapshot.workbook !== observed) {observed = snapshot.workbook; revisions.push(observed.revision);}});
    const kindRead = vi.fn(() => {if (behavior === "throws") throw Error("kind was read after validation"); return "session.spliceSelection";}), axisRead = vi.fn(() => "column");
    const command = {kind: "session.shiftSelectionCells", axis: "row", operation: "delete"};
    const mutate = () => {
      Object.defineProperty(command, "kind", {get: kindRead});
      Object.defineProperty(command, "axis", {get: axisRead});
      command.operation = "insertBefore";
    };
    try {
      if (accessorAtSubmission) mutate();
      const pending = s.execute(command as WorkbookSessionCommand);
      if (!accessorAtSubmission) mutate();
      expect(await pending).toMatchObject(accessorAtSubmission ? {status: "rejected", code: "invalidCommand"} : {status: "committed"});
      await owner.flush();
      expect(kindRead).not.toHaveBeenCalled(); expect(axisRead).not.toHaveBeenCalled();
      expect(s.exportClipboardDocuments()).toEqual(clipboard); expect(s.snapshot().clipboard).toBe(before.clipboard);
      expect(s.snapshot().selection).toEqual(before.selection);
      if (accessorAtSubmission) {
        expect(s.snapshot()).toBe(before); expect(revisions).toEqual([]); expect(backend.save).not.toHaveBeenCalled();
      } else {
        const after = s.snapshot();
        expect(after.workbook.document()).toEqual(expected);
        expect(after.workbook.cell(sheetId, {row: 1, col: 1})?.input).toBe("shifted");
        expect(after.workbook.cell(sheetId, {row: 1, col: 3})?.input).toBe("row sentinel");
        expect(after.workbook.cell(sheetId, {row: 2, col: 3})?.input).toBe("wrong row source");
        expect(revisions).toEqual([before.workbook.revision + 1]); expect(backend.save).toHaveBeenCalledOnce();
        expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0}); expect(after.clipboardOverlayVisible).toBe(false);
        const reopened = await openPersistedWorkbookSession({backend, runtime: {}, onError: report, onState: () => {}});
        try {expect(reopened.session.snapshot().workbook.document()).toEqual(expected);} finally {reopened.dispose(); await reopened.flush();}
        await s.undo(); await owner.flush(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
        await s.redo(); await owner.flush(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
        expect(s.exportClipboardDocuments()).toEqual(clipboard);
      }
      expect(report).not.toHaveBeenCalled();
    } finally {stop();}
  } finally {owner.dispose(); await owner.flush();}
});
