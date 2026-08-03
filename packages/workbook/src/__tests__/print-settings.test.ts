import { describe, expect, it } from "vitest";
import {
  DEFAULT_WORKSHEET_PRINT_SETTINGS,
  normalizeWorksheetPrintSettings,
  SpreadsheetEngine,
  type PersistedState,
} from "../index";

describe("worksheet print settings", () => {
  it("normalizes custom dimensions, margins, and percentage scaling", () => {
    expect(normalizeWorksheetPrintSettings({
      orientation: "landscape",
      paperSize: { kind: "custom", widthMm: 5, heightMm: 4_000 },
      margins: { kind: "custom", topMm: -4, rightMm: 12, bottomMm: 300, leftMm: 8 },
      scaling: { kind: "percentage", percentage: 999 },
      printGridlines: true,
      printHeadings: true,
    })).toEqual({
      orientation: "landscape",
      paperSize: { kind: "custom", widthMm: 25, heightMm: 2_000 },
      margins: { kind: "custom", topMm: 0, rightMm: 12, bottomMm: 250, leftMm: 8 },
      scaling: { kind: "percentage", percentage: 400 },
      printGridlines: true,
      printHeadings: true,
    });
  });

  it("normalizes, bounds, and de-duplicates print-area ranges", () => {
    expect(normalizeWorksheetPrintSettings({
      printArea: [
        { start: { row: 8, col: 6 }, end: { row: 2, col: 1 } },
        { start: { row: 2, col: 1 }, end: { row: 8, col: 6 } },
        { start: { row: -4, col: 2 }, end: { row: 99, col: 40 } },
      ],
    }, { rows: 10, cols: 8 }).printArea).toEqual([
      { start: { row: 2, col: 1 }, end: { row: 8, col: 6 } },
      { start: { row: 0, col: 2 }, end: { row: 9, col: 7 } },
    ]);
  });

  it("normalizes, bounds, sorts, and de-duplicates manual page breaks", () => {
    const settings = normalizeWorksheetPrintSettings({
      manualRowBreaks: [8, 2, 8, 0, -4, 99, Number.NaN],
      manualColumnBreaks: [6, 1, 3, 3, 40],
    }, { rows: 10, cols: 8 });
    expect(settings.manualRowBreaks).toEqual([2, 8]);
    expect(settings.manualColumnBreaks).toEqual([1, 3, 6]);
  });

  it("normalizes and bounds repeating title rows and columns", () => {
    const settings = normalizeWorksheetPrintSettings({
      repeatRows: { start: 8, end: 2 },
      repeatColumns: { start: -4, end: 40 },
    }, { rows: 10, cols: 8 });
    expect(settings.repeatRows).toEqual({ start: 2, end: 8 });
    expect(settings.repeatColumns).toEqual({ start: 0, end: 7 });
  });

  it("normalizes sparse header and footer fields and bounds custom text", () => {
    const settings = normalizeWorksheetPrintSettings({
      headerFooter: {
        header: {
          left: { kind: "workbook-name" },
          center: { kind: "text", text: "x".repeat(600) },
        },
        footer: {
          center: { kind: "page-number" },
          right: { kind: "page-count" },
        },
      },
    });
    expect(settings.headerFooter).toMatchObject({
      header: {
        left: { kind: "workbook-name" },
        center: { kind: "text" },
      },
      footer: {
        center: { kind: "page-number" },
        right: { kind: "page-count" },
      },
    });
    expect(settings.headerFooter?.header?.center).toEqual({
      kind: "text",
      text: "x".repeat(500),
    });
  });

  it("persists settings per sheet and restores missing legacy settings with defaults", () => {
    const saved = { current: null as PersistedState | null };
    const persistence = {
      load: () => saved.current,
      save: (state: PersistedState) => {
        saved.current = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };
    const engine = new SpreadsheetEngine({ persistence });
    const sheetId = engine.getState().sheetOrder[0]!;
    const secondSheetId = engine.addSheet();

    expect(engine.getWorksheetPrintSettings(sheetId)).toEqual(DEFAULT_WORKSHEET_PRINT_SETTINGS);
    expect(engine.setWorksheetPrintSettings(secondSheetId, {
      orientation: "landscape",
      paperSize: { kind: "preset", id: "letter" },
      margins: { kind: "preset", id: "narrow" },
      scaling: { kind: "fit-width" },
      printGridlines: true,
      printArea: [{ start: { row: 1, col: 1 }, end: { row: 8, col: 5 } }],
      manualRowBreaks: [4, 8],
      manualColumnBreaks: [3],
      repeatRows: { start: 0, end: 1 },
      repeatColumns: { start: 0, end: 0 },
      headerFooter: {
        header: { left: { kind: "workbook-name" } },
        footer: { center: { kind: "page-number" } },
      },
    })).toBe(true);
    expect(saved.current?.sheets[secondSheetId]?.printSettings).toEqual({
      orientation: "landscape",
      paperSize: { kind: "preset", id: "letter" },
      margins: { kind: "preset", id: "narrow" },
      scaling: { kind: "fit-width" },
      printGridlines: true,
      printHeadings: false,
      printArea: [{ start: { row: 1, col: 1 }, end: { row: 8, col: 5 } }],
      manualRowBreaks: [4, 8],
      manualColumnBreaks: [3],
      repeatRows: { start: 0, end: 1 },
      repeatColumns: { start: 0, end: 0 },
      headerFooter: {
        header: { left: { kind: "workbook-name" } },
        footer: { center: { kind: "page-number" } },
      },
    });

    const restored = new SpreadsheetEngine({ persistence });
    expect(restored.getWorksheetPrintSettings(secondSheetId)).toEqual(
      saved.current?.sheets[secondSheetId]?.printSettings,
    );

    const legacy = JSON.parse(JSON.stringify(saved.current)) as PersistedState;
    delete legacy.sheets[sheetId]?.printSettings;
    saved.current = legacy;
    const restoredLegacy = new SpreadsheetEngine({ persistence });
    expect(restoredLegacy.getWorksheetPrintSettings(sheetId)).toEqual(
      DEFAULT_WORKSHEET_PRINT_SETTINGS,
    );
  });

  it("tracks print areas, manual breaks, and repeating titles through structural edits", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 20, cols: 10 });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setWorksheetPrintSettings(sheetId, {
      printArea: [{ start: { row: 2, col: 1 }, end: { row: 5, col: 3 } }],
      manualRowBreaks: [2, 5],
      manualColumnBreaks: [1, 3],
      repeatRows: { start: 2, end: 5 },
      repeatColumns: { start: 1, end: 3 },
    });

    expect(engine.insertRows(sheetId, 4, 2)).toBe(true);
    expect(engine.getWorksheetPrintSettings(sheetId)?.printArea).toEqual([
      { start: { row: 2, col: 1 }, end: { row: 7, col: 3 } },
    ]);
    expect(engine.getWorksheetPrintSettings(sheetId)?.manualRowBreaks).toEqual([2, 7]);
    expect(engine.getWorksheetPrintSettings(sheetId)?.repeatRows).toEqual({ start: 2, end: 7 });
    expect(engine.deleteColumns(sheetId, 1, 3)).toBe(true);
    expect(engine.getWorksheetPrintSettings(sheetId)?.printArea).toBeUndefined();
    expect(engine.getWorksheetPrintSettings(sheetId)?.manualColumnBreaks).toEqual([1]);
    expect(engine.getWorksheetPrintSettings(sheetId)?.repeatColumns).toBeUndefined();
    expect(engine.deleteRows(sheetId, 2)).toBe(true);
    expect(engine.getWorksheetPrintSettings(sheetId)?.manualRowBreaks).toEqual([2, 6]);
    expect(engine.getWorksheetPrintSettings(sheetId)?.repeatRows).toEqual({ start: 2, end: 6 });
  });
});
