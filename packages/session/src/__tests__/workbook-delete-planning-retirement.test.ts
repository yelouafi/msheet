import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
const planning = vi.hoisted(() => ({mode: "normal" as "normal" | "unavailable" | "throws", calls: vi.fn()}));
vi.mock("@msheet/workbook-runtime", async importOriginal => {
  const actual = await importOriginal<typeof import("@msheet/workbook-runtime")>();
  return {...actual, createWorkbookRuntime: (...args: Parameters<typeof actual.createWorkbookRuntime>) => {
    const runtime = actual.createWorkbookRuntime(...args);
    return {...runtime, checkCellShift: async (...input: Parameters<typeof runtime.checkCellShift>) => {
      planning.calls(...input);
      if (planning.mode === "throws") throw Error("planning failed");
      if (planning.mode === "unavailable") return {status: "unavailable" as const, revision: runtime.snapshot().revision, code: "invalidRange", message: "Planning rejected this shift."};
      return runtime.checkCellShift(...input);
    }};
  }};
});
import {createWorkbookSession, getWorkbookCellShiftReadModel} from "../runtime";
it.each(["unavailable", "throws"] as const)("disables original deletion choices when planning %s without mutating workbook", async mode => {
  const report = vi.fn(), session = createWorkbookSession({rows: 8, cols: 8}, report);
  try {
    session.selectCell("sheet-1", {row: 2, col: 2});
    const before = session.snapshot();
    const publications = vi.fn(), stop = session.subscribe(publications);
    planning.mode = mode; planning.calls.mockClear();
    try {
      await session.requestCellShiftAvailability();
      const model = getWorkbookCellShiftReadModel(session.snapshot());
      expect(model.status).toBe("ready");
      expect(model.options.filter(option => option.operation === "delete")).toHaveLength(2);
      expect(model.options.filter(option => option.operation === "delete").every(option => !option.enabled)).toBe(true);
      expect(model.retryable).toBe(mode === "throws");
      expect(session.snapshot().workbook).toBe(before.workbook);
      expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(session.snapshot().history).toEqual(before.history);
      expect(session.snapshot().selection).toEqual(before.selection);
      expect(publications.mock.calls).toHaveLength(2);
      expect(publications.mock.calls.every(([snapshot]) => snapshot.workbook === before.workbook)).toBe(true);
      expect(planning.calls).toHaveBeenCalledTimes(4);
      if (mode === "throws") {
        expect(model.options).toHaveLength(4);
        expect(model.options.every(option => option.reason?.code === "cellShiftPlanningFailed" && option.reason.message === "planning failed")).toBe(true);
        expect(report).not.toHaveBeenCalled();
        planning.mode = "normal";
        await session.requestCellShiftAvailability();
        expect(getWorkbookCellShiftReadModel(session.snapshot()).options).toHaveLength(4);
        expect(getWorkbookCellShiftReadModel(session.snapshot()).options.every(option => option.enabled)).toBe(true);
        expect(session.snapshot().workbook).toBe(before.workbook);
      } else expect(report).not.toHaveBeenCalled();
    } finally {stop();}
  } finally {planning.mode = "normal"; session.dispose();}
});
