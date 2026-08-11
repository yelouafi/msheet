import { describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

function createHarness() {
  const engine = new SpreadsheetEngine({ persistence: null, rows: 12, cols: 8 });
  const session = new SpreadsheetSession(engine);
  return { engine, session, sheetId: session.getState().activeSheetId };
}

describe("SpreadsheetSession worksheet outlines", () => {
  it("groups and ungroups row selections through serializable context-menu commands", () => {
    const { engine, session, sheetId } = createHarness();
    session.selection.setRange({ row: 2, col: 0 }, { row: 4, col: 7 });

    const rowMenu = session.gridContextMenu.getModel("row");
    expect(rowMenu.sections).toContainEqual({
      kind: "rowOutline",
      items: [
        { kind: "groupRows", command: { kind: "groupRows" }, enabled: true },
        { kind: "ungroupRows", command: { kind: "ungroupRows" }, enabled: false },
      ],
    });
    expect(rowMenu.dispatchCommand({ kind: "groupRows" })).toBe(true);
    expect(engine.getOutlineGroups(sheetId, "row")).toMatchObject([
      { start: 2, end: 4, collapsed: false },
    ]);

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getOutlineGroups(sheetId, "row")).toEqual([]);
    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getOutlineGroups(sheetId, "row")).toHaveLength(1);

    expect(session.gridContextMenu.getModel("row").dispatchCommand({
      kind: "ungroupRows",
    })).toBe(true);
    expect(engine.getOutlineGroups(sheetId, "row")).toEqual([]);
  });

  it("collapses renderer commands as one history entry and skips hidden axes", () => {
    const { engine, session, sheetId } = createHarness();
    session.selection.setRange({ row: 1, col: 0 }, { row: 3, col: 7 });
    expect(session.structural.dispatch({ kind: "groupRows" })).toBe(true);
    const group = engine.getOutlineGroups(sheetId, "row")[0]!;

    expect(session.structural.dispatch({
      kind: "setOutlineGroupCollapsed",
      axis: "row",
      groupId: group.id,
      collapsed: true,
    })).toBe(true);
    expect(engine.getEffectiveHiddenRows(sheetId)).toMatchObject({
      1: true,
      2: true,
      3: true,
    });

    session.selection.setActiveCell({ row: 2, col: 0 });
    expect(session.getState().selection.activeCell).toEqual({ row: 4, col: 0 });

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getOutlineGroups(sheetId, "row")[0]?.collapsed).toBe(false);
    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getOutlineGroups(sheetId, "row")[0]?.collapsed).toBe(true);
  });

  it("creates column groups through the column context menu", () => {
    const { engine, session, sheetId } = createHarness();
    session.selection.setRange({ row: 0, col: 1 }, { row: 11, col: 3 });
    const model = session.gridContextMenu.getModel("column");
    expect(model.dispatchCommand({ kind: "groupColumns" })).toBe(true);
    expect(engine.getOutlineGroups(sheetId, "column")).toMatchObject([
      { start: 1, end: 3 },
    ]);
  });

  it("composes collapsed groups into the print read model", () => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellInput(sheetId, 1, 0, "hidden detail");
    engine.setCellInput(sheetId, 4, 0, "visible summary");
    expect(engine.groupRows(sheetId, 1, 3)).toBe(true);
    const group = engine.getOutlineGroups(sheetId, "row")[0]!;
    expect(engine.setOutlineGroupCollapsed(sheetId, "row", group.id, true)).toBe(true);

    const sheet = session.printing.getReadModel().sheets[0]!;
    expect(sheet.hiddenRows).toMatchObject({ 1: true, 2: true, 3: true });
    expect(sheet.cells.map((cell) => cell.text)).toContain("visible summary");
    expect(sheet.cells.map((cell) => cell.text)).not.toContain("hidden detail");
  });
});
