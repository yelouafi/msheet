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
    })).toBe(true);
    expect(saved.current?.sheets[secondSheetId]?.printSettings).toEqual({
      orientation: "landscape",
      paperSize: { kind: "preset", id: "letter" },
      margins: { kind: "preset", id: "narrow" },
      scaling: { kind: "fit-width" },
      printGridlines: true,
      printHeadings: false,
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
});
