import { describe, expect, it } from "vitest";
import {
  parseNativeWorkbook,
  serializeNativeWorkbook,
  SpreadsheetEngine,
} from "../index";

describe("durable cell notes", () => {
  it("round-trips author and text through the native workbook format", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 1, 2, "Cell content");
    const state = engine.createPersistedState();
    state.sheets[sheetId]!.cells["1,2"]!.note = {
      author: "Ada",
      text: "A plain note",
    };

    const restored = parseNativeWorkbook(serializeNativeWorkbook(state)).state;

    expect(restored.sheets[sheetId]!.cells["1,2"]).toMatchObject({
      input: "Cell content",
      note: { author: "Ada", text: "A plain note" },
    });
  });

  it("moves and deletes notes atomically with their owning cells", () => {
    const source = new SpreadsheetEngine({ persistence: null });
    const sheetId = source.getState().sheetOrder[0]!;
    source.setCellInput(sheetId, 2, 1, "Move me");
    const state = source.createPersistedState();
    state.sheets[sheetId]!.cells["2,1"]!.note = {
      author: "Lin",
      text: "Moves with the cell",
    };
    const engine = new SpreadsheetEngine({
      persistence: { load: () => state, save: () => {} },
    });

    expect(engine.insertRows(sheetId, 0, 1)).toBe(true);
    expect(engine.getCellData(sheetId, 3, 1)?.note).toEqual({
      author: "Lin",
      text: "Moves with the cell",
    });
    expect(engine.getCellData(sheetId, 2, 1)).toBeUndefined();

    expect(engine.deleteRows(sheetId, 3, 1)).toBe(true);
    expect(engine.getCellData(sheetId, 3, 1)).toBeUndefined();
  });
});
