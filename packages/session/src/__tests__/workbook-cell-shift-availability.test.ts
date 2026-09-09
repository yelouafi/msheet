import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookCellShiftReadModel} from "../workbook-cell-shift-selection";

it("checks explicitly and shares current selection results without changing workbook history", async () => {
  const session = createWorkbookSession({rows: 500, cols: 12}, () => {});
  try {
    await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 400}, (_, row) => ({row, col: 0, input: `=${row}+1`}))});
    session.goTo("C11");
    const before = session.snapshot(), published = vi.fn(), unsubscribe = session.subscribe(published);
    try {
      for (let i = 0; i < 20; i++) expect(getWorkbookCellShiftReadModel(session.snapshot())).toMatchObject({status: "unchecked", canCheck: true});
      expect(published).not.toHaveBeenCalled();
      const first = session.requestCellShiftAvailability();
      expect(session.requestCellShiftAvailability()).toBe(first);
      expect(getWorkbookCellShiftReadModel(session.snapshot()).status).toBe("checking");
      await first;
      expect(getWorkbookCellShiftReadModel(session.snapshot()).options.every(option => option.enabled)).toBe(true);
      expect(session.requestCellShiftAvailability()).toBe(first);
      expect(published).toHaveBeenCalledTimes(2);
      expect(session.snapshot().workbook).toBe(before.workbook);
      expect(session.snapshot().history).toEqual(before.history);
      await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 499, col: 11, input: "publish"}]});
      expect(getWorkbookCellShiftReadModel(session.snapshot()).status).toBe("unchecked");
      const next = session.requestCellShiftAvailability(); expect(next).not.toBe(first); await next;
      expect(getWorkbookCellShiftReadModel(session.snapshot()).status).toBe("ready");
    } finally {unsubscribe();}
  } finally {session.dispose();}
});

it("disables overflowing shifts before submission and retains snapshot-specific results", async () => {
  const session = createWorkbookSession({rows: 3, cols: 3}, () => {});
  try {
    session.goTo("B3"); await session.pasteText("keep"); session.goTo("B2");
    const before = session.snapshot().workbook;
    await session.requestCellShiftAvailability();
    const checked = session.snapshot(), model = getWorkbookCellShiftReadModel(checked);
    expect(model.options.find(option => option.operation === "insert" && option.axis === "row")).toMatchObject({enabled: false, reason: {message: expect.any(String)}});
    expect(model.options.find(option => option.operation === "delete" && option.axis === "row")?.enabled).toBe(true);
    expect(session.snapshot().workbook).toBe(before);
    session.goTo("A1");
    expect(getWorkbookCellShiftReadModel(session.snapshot()).status).toBe("unchecked");
    expect(getWorkbookCellShiftReadModel(checked)).toEqual(model);
  } finally {session.dispose();}
});

it.each(["navigation", "edit", "dispose"] as const)("discards pending checks after %s even if the selected coordinates return", async change => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  session.goTo("B2");
  const pending = session.requestCellShiftAvailability();
  if (change === "navigation") {session.goTo("C3"); session.goTo("B2");}
  else if (change === "edit") {session.beginEdit(); session.cancelEdit();}
  else session.dispose();
  await pending;
  if (change !== "dispose") {
    expect(getWorkbookCellShiftReadModel(session.snapshot()).status).toBe("unchecked");
    await session.requestCellShiftAvailability();
    expect(getWorkbookCellShiftReadModel(session.snapshot()).status).toBe("ready");
  }
  session.dispose();
});
