import { describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "../index";
import { roundTripWorkbookDocument } from "./helpers/workbook-document";

describe("durable cell hyperlinks", () => {
  it("sets, updates, and removes links through workbook-owned mutations", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    const targetSheetId = engine.addSheet();
    engine.setCellInput(sheetId, 0, 0, "Documentation");

    expect(engine.setCellHyperlink(sheetId, 0, 0, {
      kind: "external",
      target: "https://example.com/docs",
      tooltip: "Open docs",
    })).toBe(true);
    expect(engine.setCellHyperlink(sheetId, 0, 0, {
      kind: "range",
      sheetId: targetSheetId,
      range: { start: { row: 2, col: 1 }, end: { row: 3, col: 2 } },
    })).toBe(true);
    expect(engine.getCellData(sheetId, 0, 0)?.hyperlink).toEqual({
      kind: "range",
      sheetId: targetSheetId,
      range: { start: { row: 2, col: 1 }, end: { row: 3, col: 2 } },
    });

    expect(engine.removeCellHyperlink(sheetId, 0, 0)).toBe(true);
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("Documentation");
    expect(engine.getCellData(sheetId, 0, 0)?.hyperlink).toBeUndefined();
    expect(engine.removeCellHyperlink(sheetId, 0, 0)).toBe(false);
  });

  it("preserves omitted links in batch writes and honors explicit replace or clear metadata", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Original");
    engine.setCellHyperlink(sheetId, 0, 0, {
      kind: "external",
      target: "https://example.com/original",
    });

    engine.writeCells([{
      kind: "input",
      sheetId,
      row: 0,
      col: 0,
      input: "Edited",
    }]);
    expect(engine.getCellData(sheetId, 0, 0)?.hyperlink).toMatchObject({
      target: "https://example.com/original",
    });

    engine.writeCells([{
      kind: "input",
      sheetId,
      row: 0,
      col: 0,
      input: "Replaced",
      hyperlink: { kind: "external", target: "mailto:team@example.com" },
    }]);
    expect(engine.getCellData(sheetId, 0, 0)?.hyperlink).toEqual({
      kind: "external",
      target: "mailto:team@example.com",
    });

    engine.writeCells([{
      kind: "input",
      sheetId,
      row: 0,
      col: 0,
      input: "Unlinked",
      hyperlink: null,
    }]);
    expect(engine.getCellData(sheetId, 0, 0)?.hyperlink).toBeUndefined();
  });

  it("round-trips target and display metadata through a detached workbook document", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Cell text");
    const state = engine.createPersistedState();
    state.sheets[sheetId]!.cells["0,0"]!.hyperlink = {
      kind: "external",
      target: "https://example.com/path",
      location: "section-2",
      tooltip: "Open example",
      display: "Separate display metadata",
    };

    const restored = roundTripWorkbookDocument(state);

    expect(restored.sheets[sheetId]!.cells["0,0"]).toMatchObject({
      input: "Cell text",
      hyperlink: {
        kind: "external",
        target: "https://example.com/path",
        location: "section-2",
        tooltip: "Open example",
        display: "Separate display metadata",
      },
    });
  });

  it("updates range and named-range hyperlink targets through structural edits", () => {
    const source = new SpreadsheetEngine({ persistence: null });
    const linksSheetId = source.getState().sheetOrder[0]!;
    const targetSheetId = source.addSheet();
    source.setCellInput(linksSheetId, 0, 0, "Range target");
    source.setCellInput(linksSheetId, 1, 0, "Named target");
    expect(source.defineNamedRange("Destination", {
      sheetId: targetSheetId,
      start: { row: 2, col: 1 },
      end: { row: 3, col: 1 },
    })).toBe(true);
    const state = source.createPersistedState();
    state.sheets[linksSheetId]!.cells["0,0"]!.hyperlink = {
      kind: "range",
      sheetId: targetSheetId,
      range: { start: { row: 2, col: 1 }, end: { row: 3, col: 1 } },
    };
    state.sheets[linksSheetId]!.cells["1,0"]!.hyperlink = {
      kind: "namedRange",
      name: "Destination",
    };
    const engine = new SpreadsheetEngine({
      persistence: { load: () => state, save: () => {} },
    });

    expect(engine.insertRows(targetSheetId, 0, 1)).toBe(true);
    expect(engine.getCellData(linksSheetId, 0, 0)?.hyperlink).toEqual({
      kind: "range",
      sheetId: targetSheetId,
      range: { start: { row: 3, col: 1 }, end: { row: 4, col: 1 } },
    });
    expect(engine.renameNamedRange("Destination", "RenamedDestination")).toBe(true);
    expect(engine.getCellData(linksSheetId, 1, 0)?.hyperlink).toEqual({
      kind: "namedRange",
      name: "RenamedDestination",
    });
    expect(engine.deleteRows(targetSheetId, 3, 2)).toBe(true);
    expect(engine.getCellData(linksSheetId, 0, 0)?.hyperlink).toBeUndefined();
  });
});
