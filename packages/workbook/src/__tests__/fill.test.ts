import { describe, expect, it } from "vitest";
import { createBorderEdgeKey, getCellBorderStyle } from "@msheet/core/borders";
import { buildDateSerial } from "@msheet/core/temporal";
import { SpreadsheetEngine } from "../SpreadsheetEngine";
import { unwrapCellValue } from "./helpers/cell-values";
import { roundTripWorkbookDocument } from "./helpers/workbook-document";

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

  it("uses bounded weekday arithmetic and rejects unsafe or out-of-range results", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    engine.setCellInput(sheetId, 0, 0, "2026-08-14");
    expect(engine.fillRange(sheetId, {
      start: { row: 0, col: 0 }, end: { row: 1, col: 0 },
    }, { kind: "series", direction: "down", seriesType: "weekday", step: 6 }))
      .toMatchObject({ ok: true, changed: true });
    expect(value(engine, sheetId, 1, 0)).toBe(buildDateSerial(2026, 8, 24));

    engine.setCellInput(sheetId, 0, 1, "2026-08-14");
    expect(engine.fillRange(sheetId, {
      start: { row: 0, col: 1 }, end: { row: 1, col: 1 },
    }, {
      kind: "series",
      direction: "down",
      seriesType: "weekday",
      step: Number.MAX_SAFE_INTEGER,
    })).toEqual({ ok: true, changed: false, changedCount: 0 });
    expect(engine.getCellData(sheetId, 1, 1)).toBeUndefined();

    engine.setCellInput(sheetId, 0, 2, "2026-08-14");
    expect(engine.fillRange(sheetId, {
      start: { row: 0, col: 2 }, end: { row: 1, col: 2 },
    }, {
      kind: "series",
      direction: "down",
      seriesType: "weekday",
      step: 1_000_000,
    })).toMatchObject({ ok: true, changed: true });
    expect(value(engine, sheetId, 1, 2))
      .toBe(buildDateSerial(2026, 8, 14) + 1_400_000);

    expect(engine.fillRange(sheetId, {
      start: { row: 0, col: 1 }, end: { row: 1, col: 1 },
    }, {
      kind: "series",
      direction: "down",
      seriesType: "weekday",
      step: 1e16,
    })).toEqual({ ok: true, changed: false, changedCount: 0 });
  });

  it("rejects fills intersecting merged ranges without writing hidden cells", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    engine.setCellInput(sheetId, 0, 0, "Seed");
    expect(engine.mergeRange(sheetId, {
      topLeft: { row: 1, col: 0 },
      bottomRight: { row: 2, col: 0 },
    })).toMatchObject({ ok: true, changed: true });

    expect(engine.fillRange(sheetId, {
      start: { row: 0, col: 0 }, end: { row: 2, col: 0 },
    }, { kind: "copy", direction: "down" }))
      .toEqual({ ok: true, changed: false, changedCount: 0 });
    expect(engine.getState().sheets[sheetId]?.cells["1,0"]).toBeUndefined();
    expect(engine.getState().sheets[sheetId]?.cells["2,0"]).toBeUndefined();

    expect(engine.splitRange(sheetId, {
      topLeft: { row: 1, col: 0 },
      bottomRight: { row: 2, col: 0 },
    })).toBe(true);
    expect(value(engine, sheetId, 1, 0)).toBeNull();
    expect(value(engine, sheetId, 2, 0)).toBeNull();
  });

  it("copies and clears cell-owned borders in the same persisted mutation", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    engine.patchBorderEdges(sheetId, [{
      key: createBorderEdgeKey("horizontal", 0, 0),
      owner: "end",
      style: { color: "#ef4444", width: 3, lineStyle: "solid" },
    }, {
      key: createBorderEdgeKey("vertical", 1, 1),
      owner: "start",
      style: { color: "#2563eb", width: 1, lineStyle: "dashed" },
    }]);
    let notifications = 0;
    const unsubscribe = engine.subscribe(() => { notifications += 1; });

    expect(engine.fillRange(sheetId, {
      start: { row: 0, col: 0 }, end: { row: 1, col: 0 },
    }, { kind: "copy", direction: "down" })).toMatchObject({ ok: true, changed: true });
    unsubscribe();
    const sheet = engine.getState().sheets[sheetId]!;
    expect(getCellBorderStyle(sheet.borderEdges, 1, 0, "top"))
      .toMatchObject({ color: "#ef4444", width: 3, lineStyle: "solid" });
    expect(getCellBorderStyle(sheet.borderEdges, 1, 0, "right")).toBeUndefined();
    expect(engine.getCellData(sheetId, 1, 0)).toBeUndefined();
    expect(notifications).toBe(1);

    const restored = new SpreadsheetEngine({
      persistence: {
        load: () => roundTripWorkbookDocument(engine.createWorkbookDocument()),
        save: () => {},
      },
    });
    const restoredSheetId = firstSheetId(restored);
    expect(getCellBorderStyle(
      restored.getState().sheets[restoredSheetId]!.borderEdges,
      1,
      0,
      "top",
    )).toMatchObject({ color: "#ef4444", width: 3, lineStyle: "solid" });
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
        load: () => roundTripWorkbookDocument(engine.createWorkbookDocument()),
        save: () => {},
      },
    });
    const restoredSheetId = firstSheetId(restored);
    expect(value(restored, restoredSheetId, 2, 0)).toBe("Allowed");
    expect(restored.getCellData(restoredSheetId, 2, 0)?.format?.bold).toBe(true);
    expect(restored.getDataValidationRule(restoredSheetId, { row: 2, col: 0 }))
      .not.toBeNull();
  });

  it("replaces stale conditional formats and reanchors copied formulas", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "stale");
    engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: { type: "formula", formula: "=A1>0" },
      format: { bgColor: "#dcfce7" },
    });
    engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      condition: { type: "formula", formula: "=FALSE" },
      format: { italic: true },
    });

    expect(engine.fillRange(sheetId, {
      start: { row: 0, col: 0 }, end: { row: 1, col: 0 },
    }, { kind: "copy", direction: "down" })).toMatchObject({ ok: true, changed: true });

    const targetRules = engine.getState().sheets[sheetId]!.conditionalFormats
      ?.filter((rule) => rule.ranges.some((range) => range.start.row === 1));
    expect(targetRules).toMatchObject([{
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      condition: { type: "formula", formula: "=A2>0" },
      format: { bgColor: "#dcfce7" },
    }]);
  });

  it("rolls back conditional formats with every other fill store on rejection", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    engine.setCellInput(sheetId, 0, 0, "Blocked");
    engine.setCellInput(sheetId, 1, 0, "Destination");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      source: { kind: "literal", values: ["Allowed"] },
      invalidBehavior: "reject",
      allowBlank: false,
    });
    engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: { type: "formula", formula: '=A1="Blocked"' },
      format: { bold: true },
    });
    engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      condition: { type: "formula", formula: "=FALSE" },
      format: { italic: true },
    });
    const before = JSON.stringify(engine.getState().sheets[sheetId]!.conditionalFormats);
    let notifications = 0;
    const unsubscribe = engine.subscribe(() => { notifications += 1; });

    expect(engine.fillRange(sheetId, {
      start: { row: 0, col: 0 }, end: { row: 1, col: 0 },
    }, { kind: "copy", direction: "down" })).toMatchObject({ ok: false, changed: false });
    unsubscribe();
    expect(JSON.stringify(engine.getState().sheets[sheetId]!.conditionalFormats)).toBe(before);
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Destination");
    expect(notifications).toBe(0);
  });

  it("splits conditional-format copies at non-reversible formula boundaries", () => {
    const engine = createEngine();
    const sheetId = firstSheetId(engine);
    engine.setCellInput(sheetId, 5, 0, "1");
    engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 5, col: 0 }, end: { row: 5, col: 0 } }],
      condition: { type: "formula", formula: "=AND(A6=1,A4=1)" },
      format: { bold: true },
    });

    expect(engine.fillRange(sheetId, {
      start: { row: 0, col: 0 }, end: { row: 5, col: 0 },
    }, { kind: "copy", direction: "up" })).toMatchObject({ ok: true, changed: true });

    const rules = engine.getState().sheets[sheetId]!.conditionalFormats ?? [];
    expect(rules).toHaveLength(3);
    const boundary = rules.find((rule) => rule.ranges.some((range) => range.start.row === 0));
    expect(boundary).toMatchObject({
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
    });
    expect(boundary?.condition.type === "formula" ? boundary.condition.formula : "")
      .toContain("#REF!");
    expect(rules.find((rule) => rule.ranges.some((range) => range.start.row === 2)))
      .toMatchObject({
        ranges: [{ start: { row: 2, col: 0 }, end: { row: 4, col: 0 } }],
        condition: { type: "formula", formula: "=AND(A3=1,A1=1)" },
      });
  });
});
