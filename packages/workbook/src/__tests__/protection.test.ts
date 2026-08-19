import { describe, expect, it } from "vitest";
import {
  DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS,
  normalizeWorksheetProtection,
  parseNativeWorkbook,
  serializeNativeWorkbook,
  SpreadsheetEngine,
  type PersistedState,
} from "../index";

describe("worksheet protection", () => {
  it("normalizes permissions, verifiers, editable ranges, and grid limits", () => {
    expect(normalizeWorksheetProtection({
      permissions: {
        ...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS,
        formatCells: true,
        sort: true,
      },
      verifier: { kind: "legacy", hash: "beef" },
      editableRanges: [{
        name: " Inputs ",
        ranges: [{ start: { row: 4, col: 3 }, end: { row: 1, col: 0 } }],
        access: { kind: "open" },
      }, {
        name: "Manager",
        ranges: [{ start: { row: 2, col: 2 }, end: { row: 2, col: 2 } }],
        access: {
          kind: "password",
          verifier: {
            kind: "modern",
            algorithm: "SHA-512",
            hashValue: "AQIDBA==",
            saltValue: "BQYHCA==",
            spinCount: 100_000,
          },
        },
      }],
    }, { rows: 6, cols: 5 })).toEqual({
      permissions: {
        ...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS,
        formatCells: true,
        sort: true,
      },
      verifier: { kind: "legacy", hash: "BEEF" },
      editableRanges: [{
        name: "Inputs",
        ranges: [{ start: { row: 1, col: 0 }, end: { row: 4, col: 3 } }],
        access: { kind: "open" },
      }, {
        name: "Manager",
        ranges: [{ start: { row: 2, col: 2 }, end: { row: 2, col: 2 } }],
        access: {
          kind: "password",
          verifier: {
            kind: "modern",
            algorithm: "SHA-512",
            hashValue: "AQIDBA==",
            saltValue: "BQYHCA==",
            spinCount: 100_000,
          },
        },
      }],
    });
  });

  it("persists worksheet and cell protection through native storage", () => {
    let saved: PersistedState | null = null;
    const persistence = {
      load: () => saved,
      save: (state: PersistedState) => {
        saved = parseNativeWorkbook(serializeNativeWorkbook(state)).state;
      },
    };
    const engine = new SpreadsheetEngine({ persistence });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Input");
    expect(engine.setCellProtection(sheetId, [{ row: 0, col: 0 }], {
      locked: false,
      hiddenFormula: true,
    })).toMatchObject({ ok: true });
    expect(engine.setWorksheetProtection(sheetId, {
      permissions: { formatCells: true, insertRows: true },
      editableRanges: [{
        name: "InputRange",
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 3, col: 1 } }],
        access: { kind: "open" },
      }],
    })).toBe(true);

    const restored = new SpreadsheetEngine({ persistence });
    expect(restored.getWorksheetProtection(sheetId)).toEqual(engine.getWorksheetProtection(sheetId));
    expect(restored.getCellProtection(sheetId, { row: 0, col: 0 })).toEqual({
      locked: false,
      hiddenFormula: true,
    });

    const invalidPermission = engine.createPersistedState();
    (invalidPermission.sheets[sheetId]!.protection!.permissions as unknown as Record<string, unknown>)
      .formatCells = "yes";
    expect(() => serializeNativeWorkbook(invalidPermission)).toThrowError(/permissions must be booleans/i);

    const invalidCell = engine.createPersistedState();
    (invalidCell.sheets[sheetId]!.cells["0,0"]!.format as unknown as Record<string, unknown>)
      .locked = "yes";
    expect(() => serializeNativeWorkbook(invalidCell)).toThrowError(/invalid protection formatting/i);
  });

  it("moves and removes editable ranges during structural edits", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 20, cols: 10 });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setWorksheetProtection(sheetId, {
      editableRanges: [{
        name: "Inputs",
        ranges: [
          { start: { row: 2, col: 1 }, end: { row: 5, col: 3 } },
          { start: { row: 8, col: 6 }, end: { row: 9, col: 7 } },
        ],
        access: { kind: "open" },
      }],
    });

    expect(engine.insertRows(sheetId, 4, 2)).toBe(true);
    expect(engine.getWorksheetProtection(sheetId)?.editableRanges?.[0]?.ranges).toEqual([
      { start: { row: 2, col: 1 }, end: { row: 7, col: 3 } },
      { start: { row: 10, col: 6 }, end: { row: 11, col: 7 } },
    ]);
    expect(engine.deleteColumns(sheetId, 1, 3)).toBe(true);
    expect(engine.getWorksheetProtection(sheetId)?.editableRanges?.[0]?.ranges).toEqual([
      { start: { row: 10, col: 3 }, end: { row: 11, col: 4 } },
    ]);
    expect(engine.deleteRows(sheetId, 10, 2)).toBe(true);
    expect(engine.getWorksheetProtection(sheetId)?.editableRanges).toBeUndefined();
  });
});
