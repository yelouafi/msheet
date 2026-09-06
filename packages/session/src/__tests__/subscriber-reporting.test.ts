import { expect, it, vi } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

it.each([false, true])("finalizes cut history despite subscriber and reporter failures (reporter supplied: %s)", reporterSupplied => {
  const log = vi.spyOn(console, "error").mockImplementation(() => {throw new Error("Host logging unavailable");});
  try {
    const reporter = vi.fn(() => {throw new Error("Reporter failed");});
    const engine = new SpreadsheetEngine({rows: 10, cols: 10, persistence: null});
    const session = new SpreadsheetSession(engine, reporterSupplied ? {onListenerError: reporter} : {});
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "source");
    session.selection.setActiveCell({row: 0, col: 0}); session.clipboard.cut();
    session.selection.setActiveCell({row: 2, col: 2});
    const first = vi.fn(() => {throw new Error("Subscriber failed");}), later = vi.fn();
    session.subscribe(first); session.subscribe(later);
    expect(session.clipboard.paste()).toEqual({ok: true});
    expect(engine.getCellData(sheetId, 2, 2)?.input).toBe("source");
    expect(session.getState().undoStack).toHaveLength(1);
    expect(session.clipboard.getPayload()).toBeNull();
    expect(first).toHaveBeenCalled();
    expect(later).toHaveBeenCalledTimes(first.mock.calls.length);
    expect(reporter).toHaveBeenCalledTimes(reporterSupplied ? first.mock.calls.length : 0);
    session.undo();
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("source");
    expect(later).toHaveBeenCalledTimes(first.mock.calls.length);
    expect(log).not.toHaveBeenCalled();
  } finally {log.mockRestore();}
});
