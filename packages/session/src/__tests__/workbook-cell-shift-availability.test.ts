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
      expect(getWorkbookCellShiftReadModel(session.snapshot()).options).toHaveLength(4);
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

it.each((["row", "column"] as const).flatMap(axis => (["locked", "partial", "open"] as const).map(mode => ({axis, mode}))))("uses workbook lane protection for $mode $axis deletion availability", async ({axis, mode}) => {
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  const session = createWorkbookSession({rows: 8, cols: 8}, error => {throw error;});
  const sheetId = "sheet-1", start = {row: 1, col: 1};
  try {
    expect(await session.execute({kind: "sheet.protect", sheetId, definition: {
      permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, deleteRows: mode !== "open", deleteColumns: mode !== "open"},
      ...(mode === "locked" ? {} : {editableRanges: [{name: "Lane", ranges: [{start, end: axis === "row" ? {row: mode === "open" ? 7 : 6, col: 1} : {row: 1, col: mode === "open" ? 7 : 6}}], access: {kind: "open" as const}}]}),
    }})).toMatchObject({status: "committed"});
    session.selectCell(sheetId, start); const before = session.snapshot();
    await session.requestCellShiftAvailability();
    const option = getWorkbookCellShiftReadModel(session.snapshot()).options.find(candidate => candidate.operation === "delete" && candidate.axis === axis);
    expect(option).toMatchObject({checkable: true, enabled: mode === "open"});
    if (mode !== "open") expect(option?.reason?.code).toBe("worksheetProtected");
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
    expect(await session.execute({kind: "session.shiftSelectionCells", axis, operation: "delete"})).toMatchObject(mode === "open" ? {status: "committed"} : {status: "rejected", code: "worksheetProtected"});
    if (mode !== "open") {expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);}
  } finally {session.dispose();}
});
