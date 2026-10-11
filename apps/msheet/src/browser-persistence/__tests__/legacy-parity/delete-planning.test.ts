import {expect, it, vi} from "vitest";
vi.mock("@msheet/session", () => {throw Error("Use current session entry");});
vi.mock("@msheet/workbook-runtime", async importOriginal => {
  const actual = await importOriginal<typeof import("@msheet/workbook-runtime")>();
  return {...actual, createWorkbookRuntime: (...args: Parameters<typeof actual.createWorkbookRuntime>) => {
    const runtime = actual.createWorkbookRuntime(...args);
    return {...runtime, checkCellShift: async () => ({status: "unavailable" as const, revision: runtime.snapshot().revision, code: "invalidRange", message: "Planning rejected this shift."})};
  }};
});
import {getWorkbookCellShiftReadModel} from "@msheet/session/runtime";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";
it("does not save the original 8x8 workbook when deletion planning is unavailable", async () => {
  const save = vi.fn(async (_raw: Uint8Array) => {}), report = vi.fn();
  const owner = await openPersistedWorkbookSession({backend: {load: async () => null, save}, runtime: {rows: 8, cols: 8}, onError: report, onState: () => {}});
  try {
    const session = owner.session;
    session.selectCell("sheet-1", {row: 2, col: 2});
    await owner.flush(); save.mockClear();
    const before = session.snapshot();
    await session.requestCellShiftAvailability(); await owner.flush();
    expect(getWorkbookCellShiftReadModel(session.snapshot()).options.filter(option => option.operation === "delete")).toHaveLength(2);
    expect(getWorkbookCellShiftReadModel(session.snapshot()).options.filter(option => option.operation === "delete").every(option => !option.enabled)).toBe(true);
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(save).not.toHaveBeenCalled(); expect(report).not.toHaveBeenCalled();
  } finally {owner.dispose(); await owner.flush();}
});
