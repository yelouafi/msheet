import { expect, it, vi } from "vitest";
import { SpreadsheetEngine } from "../SpreadsheetEngine";

it.each([false, true])("keeps workbook notification independent of host logging (reporter supplied: %s)", reporterSupplied => {
  const log = vi.spyOn(console, "error").mockImplementation(() => {throw new Error("Host logging unavailable");});
  try {
    const reporter = vi.fn(() => {throw new Error("Reporter failed");});
    const engine = new SpreadsheetEngine({rows: 10, cols: 10, persistence: null, ...(reporterSupplied ? {onListenerError: reporter} : {})});
    const sheetId = engine.getState().sheetOrder[0]!;
    const failure = new Error("Subscriber failed"), later = vi.fn();
    engine.subscribe(() => {throw failure;});
    engine.subscribe(later);
    expect(engine.setCellInput(sheetId, 0, 0, "committed")).toEqual({ok: true});
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("committed");
    expect(later).toHaveBeenCalledTimes(1);
    expect(reporter).toHaveBeenCalledTimes(reporterSupplied ? 1 : 0);
    if (reporterSupplied) expect(reporter).toHaveBeenCalledWith(failure);
    expect(log).not.toHaveBeenCalled();
  } finally {log.mockRestore();}
});
