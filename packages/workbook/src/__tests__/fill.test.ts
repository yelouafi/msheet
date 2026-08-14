import { describe, expect, it } from "vitest";
import { buildDateSerial } from "@msheet/core/temporal";
import { SpreadsheetEngine } from "../SpreadsheetEngine";
import { parseNativeWorkbook, serializeNativeWorkbook } from "../native-workbook";
import { unwrapCellValue } from "./helpers/cell-values";

function createEngine() {
  return new SpreadsheetEngine({ persistence: null, rows: 30, cols: 12 });
}

function firstSheetId(engine: SpreadsheetEngine): string {
  return engine.getState().sheetOrder[0]!;
}

function value(engine: SpreadsheetEngine, sheetId: string, row: number, col: number) {
  return unwrapCellValue(engine.getCellData(sheetId, row, col)?.value ?? null);
}

describe("SpreadsheetEngine fill commands", () => {
  it("fills from every source edge and translates mixed formula references", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "=A1+$A$1+A$1+$A1");

    expect(engine.fillRange(sheetId, {
      start: { row: 0, col: 1 },
      end: { row: 2, col: 1 },
    }, { kind: "copy", direction: "down" })).toMatchObject({
      ok: true,
      changed: true,
      changedCount: 2,
    });
    expect(engine.getCellData(sheetId, 1, 1)?.input).toBe("=A2+$A$1+A$1+$A2");
    expect(engine.getCellData(sheetId, 2, 1)?.input).toBe("=A3+$A$1+A$1+$A3");

    engine.setCellInput(sheetId, 4, 2, "Left");
    engine.fillRange(sheetId, {
      start: { row: 4, col: 0 },
      end: { row: 4, col: 2 },
    }, { kind: "copy", direction: "left" });
    expect(value(engine, sheetId, 4, 0)).toBe("Left");
    expect(value(engine, sheetId, 4, 1)).toBe("Left");

    engine.setCellInput(sheetId, 7, 4, "Up");
    engine.fillRange(sheetId, {
      start: { row: 5, col: 4 },
      end: { row: 7, col: 4 },
    }, { kind: "copy", direction: "up" });
    expect(value(engine, sheetId, 5, 4)).toBe("Up");

    engine.setCellInput(sheetId, 9, 0, "Right");
    engine.fillRange(sheetId, {
      start: { row: 9, col: 0 },
      end: { row: 9, col: 2 },
    }, { kind: "copy", direction: "right" });
    expect(value(engine, sheetId, 9, 2)).toBe("Right");
  });

  it("fills numbers, dates, weekdays, months, and text-number patterns", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      source: { kind: "literal", values: ["10", "12", "14"] },
      invalidBehavior: "reject",
      allowBlank: false,
    });
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 3, col: 0 }, end: { row: 4, col: 0 } }],
      source: { kind: "literal", values: ["Untouched"] },
      invalidBehavior: "reject",
      allowBlank: true,
    });
    engine.fillRange(sheetId, {
      start: { row: 0, col: 0 }, end: { row: 4, col: 0 },
    }, { kind: "series", direction: "down", seriesType: "number", step: 2, stopValue: 15 });
    expect([0, 1, 2, 3, 4].map((row) => value(engine, sheetId, row, 0)))
      .toEqual([10, 12, 14, null, null]);
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })?.condition)
      .toMatchObject({ kind: "list", source: { kind: "literal", values: ["10", "12", "14"] } });
    expect(engine.getDataValidationRule(sheetId, { row: 3, col: 0 })?.condition)
      .toMatchObject({ kind: "list", source: { kind: "literal", values: ["Untouched"] } });

    engine.setCellInput(sheetId, 0, 2, "2026-08-14");
    engine.fillRange(sheetId, {
      start: { row: 0, col: 2 }, end: { row: 2, col: 2 },
    }, { kind: "series", direction: "down", seriesType: "weekday", step: 1 });
    expect([0, 1, 2].map((row) => value(engine, sheetId, row, 2)))
      .toEqual([
        buildDateSerial(2026, 8, 14),
        buildDateSerial(2026, 8, 17),
        buildDateSerial(2026, 8, 18),
      ]);

    engine.setCellInput(sheetId, 0, 3, "2026-01-31");
    engine.fillRange(sheetId, {
      start: { row: 0, col: 3 }, end: { row: 2, col: 3 },
    }, { kind: "series", direction: "down", seriesType: "month", step: 1 });
    expect([0, 1, 2].map((row) => value(engine, sheetId, row, 3)))
      .toEqual([
        buildDateSerial(2026, 1, 31),
        buildDateSerial(2026, 2, 28),
        buildDateSerial(2026, 3, 31),
      ]);

    engine.setCellInput(sheetId, 0, 4, "Item 007A");
    engine.fillRange(sheetId, {
      start: { row: 0, col: 4 }, end: { row: 2, col: 4 },
    }, { kind: "series", direction: "down", seriesType: "text-number", step: 2 });
    expect([0, 1, 2].map((row) => value(engine, sheetId, row, 4)))
      .toEqual(["Item 007A", "Item 009A", "Item 011A"]);
  });

  it("copies source formatting and validation through persistence", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    engine.setCellInput(sheetId, 0, 0, "Allowed");
    engine.formatCells(sheetId, [{ row: 0, col: 0 }], {
      bold: true,
      bgColor: "#d1fae5",
    });
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      source: { kind: "literal", values: ["Allowed"] },
      invalidBehavior: "reject",
      allowBlank: false,
    });
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
      source: { kind: "literal", values: ["Other"] },
      invalidBehavior: "reject",
      allowBlank: false,
    });

    const filled = engine.fillRange(sheetId, {
      start: { row: 0, col: 0 }, end: { row: 2, col: 0 },
    }, { kind: "copy", direction: "down" });
    expect(filled).toMatchObject({ ok: true, changed: true });
    expect(value(engine, sheetId, 1, 0)).toBe("Allowed");
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })?.condition)
      .toMatchObject({
        kind: "list",
        source: { kind: "literal", values: ["Allowed"] },
      });
    expect(engine.getCellData(sheetId, 2, 0)?.format).toMatchObject({
      bold: true,
      bgColor: "#d1fae5",
    });

    const restored = new SpreadsheetEngine({
      persistence: {
        load: () => parseNativeWorkbook(
          serializeNativeWorkbook(engine.createPersistedState()),
        ).state,
        save: () => {},
      },
    });
    const restoredSheetId = firstSheetId(restored);
    expect(value(restored, restoredSheetId, 2, 0)).toBe("Allowed");
    expect(restored.getCellData(restoredSheetId, 2, 0)?.format?.bold).toBe(true);
    expect(restored.getDataValidationRule(restoredSheetId, { row: 2, col: 0 }))
      .not.toBeNull();
  });
});
