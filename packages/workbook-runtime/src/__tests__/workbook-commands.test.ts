import { describe, expect, it, vi } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import type { WorkbookCommand } from "../commands";

describe("workbook command boundary", () => {
  it("prepares sheet changes without altering retained reads or unrelated stores", async () => {
    const workbook = new WorkbookRuntime({}, () => {});
    const initial = workbook.read();
    const result = await workbook.execute({ kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 2, cols: 3 });
    expect(result.status).toBe("committed");
    expect(initial.state.document.sheets["sheet-1"].frozenRows).toBeUndefined();
    expect(workbook.read().state.document.sheets["sheet-1"].frozenRows).toBe(2);
    expect(workbook.read().state.calculation).toBe(initial.state.calculation);
    expect(workbook.read().state.document.tables).toBe(initial.state.document.tables);
  });

  it("retains exact sheet presentation and color history through undo/redo", async () => {
    const workbook = new WorkbookRuntime({}, () => {});
    const initial = workbook.read();
    const first = await workbook.execute({ kind: "sheet.setTabColor", sheetId: "sheet-1", color: "#ABC" });
    const second = await workbook.execute({ kind: "workbook.rememberColor", color: "#123456" });
    if (first.status !== "committed" || second.status !== "committed") throw Error("Expected commits");
    await workbook.restore(second.commit.history, "undo");
    expect(workbook.read().state.document.customColors).toEqual([]);
    await workbook.restore(first.commit.history, "undo");
    expect(workbook.read().state).toBe(initial.state);
    await workbook.restore(first.commit.history, "redo");
    expect(workbook.read().state.document.sheets["sheet-1"].tabColor).toBe("#aabbcc");
  });

  it("does not publish invalid commands or semantic no-ops", async () => {
    const workbook = new WorkbookRuntime({ rows: 10, cols: 10 }, () => {});
    const initial = workbook.read();
    const listener = vi.fn();
    workbook.subscribe(listener);
    const invalid = [
      null,
      { kind: "invented" },
      { kind: "sheet.setGridlines", sheetId: "missing", visible: false },
      { kind: "sheet.setGridlines", sheetId: "__proto__", visible: false },
      { kind: "sheet.setGridlines", sheetId: "sheet-1", visible: "false" },
      { kind: "sheet.setVisibility", sheetId: "sheet-1", visibility: "hidden" },
      { kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 10, cols: 0 },
      { kind: "sheet.setFreeze", sheetId: "sheet-1", rows: -1, cols: 0 },
      { kind: "sheet.setTabColor", sheetId: "sheet-1", color: "invalid" },
    ];
    for (const command of invalid) expect((await workbook.execute(command as WorkbookCommand)).status).toBe("rejected");
    expect((await workbook.execute({ kind: "sheet.setGridlines", sheetId: "sheet-1", visible: true })).status).toBe("unchanged");
    expect(workbook.read()).toBe(initial);
    expect(listener).not.toHaveBeenCalled();
  });

  it("queues a subscriber's command with non-overlapping workbook history", async () => {
    const workbook = new WorkbookRuntime({}, () => {});
    let nested: ReturnType<WorkbookRuntime["execute"]> | undefined;
    workbook.subscribe(commit => {
      if (commit.after.revision === 1) nested = workbook.execute({ kind: "workbook.rememberColor", color: "#ABC" });
    });
    const first = await workbook.execute({ kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false });
    const second = await nested;
    if (first.status !== "committed" || second?.status !== "committed") throw Error("Expected commits");
    expect(second.commit.before).toBe(first.commit.after);
    await workbook.restore(second.commit.history, "undo");
    expect(workbook.read().state.document.sheets["sheet-1"].showGridlines).toBe(false);
    expect(workbook.read().state.document.customColors).toEqual([]);
  });
});
