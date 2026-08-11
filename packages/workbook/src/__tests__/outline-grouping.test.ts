import { describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "../SpreadsheetEngine";
import { parseNativeWorkbook, serializeNativeWorkbook } from "../native-workbook";

function createEngine() {
  return new SpreadsheetEngine({ persistence: null, rows: 12, cols: 8 });
}

describe("worksheet outline grouping", () => {
  it("creates strictly nested durable groups and derives collapsed visibility", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;

    expect(engine.groupRows(sheetId, 1, 5)).toBe(true);
    expect(engine.groupRows(sheetId, 2, 2)).toBe(true);
    expect(engine.groupRows(sheetId, 4, 4)).toBe(false);
    expect(engine.groupColumns(sheetId, 1, 3)).toBe(true);

    const rowGroups = engine.getOutlineGroups(sheetId, "row");
    const columnGroup = engine.getOutlineGroups(sheetId, "column")[0]!;
    expect(rowGroups).toMatchObject([
      { start: 1, end: 5, collapsed: false },
      { start: 2, end: 3, collapsed: false },
    ]);

    expect(engine.setOutlineGroupCollapsed(
      sheetId,
      "row",
      rowGroups[1]!.id,
      true,
    )).toBe(true);
    expect(engine.getEffectiveHiddenRows(sheetId)).toMatchObject({ 2: true, 3: true });

    expect(engine.hideRows(sheetId, 2)).toBe(false);
    expect(engine.hideRows(sheetId, 4)).toBe(true);
    expect(engine.setOutlineGroupCollapsed(
      sheetId,
      "row",
      rowGroups[1]!.id,
      false,
    )).toBe(true);
    expect(engine.isRowHidden(sheetId, 2)).toBe(false);
    expect(engine.isRowHidden(sheetId, 4)).toBe(true);

    expect(engine.setOutlineGroupCollapsed(
      sheetId,
      "column",
      columnGroup.id,
      true,
    )).toBe(true);
    expect(engine.getEffectiveHiddenColumns(sheetId)).toMatchObject({
      1: true,
      2: true,
      3: true,
    });
  });

  it("transforms group ranges through structural edits and copies metadata", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.groupRows(sheetId, 2, 3)).toBe(true);
    expect(engine.groupColumns(sheetId, 1, 2)).toBe(true);

    expect(engine.insertRows(sheetId, 3, 1)).toBe(true);
    expect(engine.getOutlineGroups(sheetId, "row")[0]).toMatchObject({
      start: 2,
      end: 5,
    });
    expect(engine.deleteColumns(sheetId, 1, 1)).toBe(true);
    expect(engine.getOutlineGroups(sheetId, "column")[0]).toMatchObject({
      start: 1,
      end: 1,
    });

    const copiedId = engine.duplicateSheet(sheetId);
    expect(copiedId).not.toBeNull();
    expect(engine.getOutlineGroups(copiedId!, "row")).toMatchObject(
      engine.getOutlineGroups(sheetId, "row"),
    );
    expect(engine.getOutlineGroups(copiedId!, "column")).toMatchObject(
      engine.getOutlineGroups(sheetId, "column"),
    );
  });

  it("applies Excel-style outline depth levels in one mutation", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.groupRows(sheetId, 1, 6)).toBe(true);
    expect(engine.groupRows(sheetId, 2, 2)).toBe(true);

    expect(engine.setOutlineLevel(sheetId, "row", 2)).toBe(true);
    expect(engine.getOutlineGroups(sheetId, "row")).toMatchObject([
      { start: 1, end: 6, collapsed: false },
      { start: 2, end: 3, collapsed: true },
    ]);
    expect(engine.setOutlineLevel(sheetId, "row", 1)).toBe(true);
    expect(engine.getOutlineGroups(sheetId, "row").every((group) => group.collapsed))
      .toBe(true);
    expect(engine.setOutlineLevel(sheetId, "row", 3)).toBe(true);
    expect(engine.getOutlineGroups(sheetId, "row").every((group) => !group.collapsed))
      .toBe(true);
    expect(engine.setOutlineLevel(sheetId, "row", 4)).toBe(false);
  });

  it("round-trips outline metadata through the native workbook envelope", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.groupRows(sheetId, 1, 3)).toBe(true);
    const group = engine.getOutlineGroups(sheetId, "row")[0]!;
    expect(engine.setOutlineGroupCollapsed(sheetId, "row", group.id, true)).toBe(true);

    const parsed = parseNativeWorkbook(
      serializeNativeWorkbook(engine.createPersistedState()),
    );
    const restored = new SpreadsheetEngine({
      persistence: { load: () => parsed.state, save: () => {} },
    });
    expect(restored.getOutlineGroups(sheetId, "row")).toEqual([{
      ...group,
      collapsed: true,
    }]);
    expect(restored.getEffectiveHiddenRows(sheetId)).toMatchObject({
      1: true,
      2: true,
      3: true,
    });
  });

  it("recalculates hidden-row-aware formulas when an outline toggles", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 2, 0, "3");
    engine.setCellInput(sheetId, 3, 0, "=SUBTOTAL(109,A1:A3)");
    expect(engine.getCellData(sheetId, 3, 0)?.value).toMatchObject({ value: 6 });

    expect(engine.groupRows(sheetId, 0, 2)).toBe(true);
    const group = engine.getOutlineGroups(sheetId, "row")[0]!;
    expect(engine.setOutlineGroupCollapsed(sheetId, "row", group.id, true)).toBe(true);
    expect(engine.getCellData(sheetId, 3, 0)?.value).toMatchObject({ value: 3 });
    expect(engine.setOutlineGroupCollapsed(sheetId, "row", group.id, false)).toBe(true);
    expect(engine.getCellData(sheetId, 3, 0)?.value).toMatchObject({ value: 6 });
  });
});
