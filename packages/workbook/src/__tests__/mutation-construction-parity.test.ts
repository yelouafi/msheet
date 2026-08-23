import { describe, expect, it } from "vitest";
import type {
  ChartSheetObjectSpec,
  DataValidationRule,
} from "@msheet/core/types";
import {
  SpreadsheetEngine,
  type WorkbookRangeFillMetadataPlan,
} from "../index";

function firstSheetId(engine: SpreadsheetEngine): string {
  return engine.getState().sheetOrder[0]!;
}

function anchor() {
  return { cell: { row: 2, col: 2 }, width: 200, height: 120 };
}

function customFormulaRule(formulaAnchor: { row: number; col: number }): DataValidationRule {
  return {
    id: "captured-rule",
    ranges: [{ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }],
    condition: {
      kind: "customFormula",
      formula: "=A1>0",
      formulaAnchor,
    },
    invalidBehavior: "reject",
    allowBlank: true,
  };
}

function metadataPlan(rule: DataValidationRule): WorkbookRangeFillMetadataPlan {
  return {
    borderPatches: [],
    conditionalFormats: [],
    dataValidationRules: [rule],
    targetCoords: [],
    targetRanges: rule.ranges,
  };
}

function rangeListRule(
  broken: unknown,
  ranges = [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
): DataValidationRule {
  return {
    id: "captured-rule",
    ranges,
    condition: {
      kind: "list",
      source: {
        kind: "range",
        sheetId: "missing-sheet",
        range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
        broken: broken as never,
      },
    },
    invalidBehavior: "reject",
    allowBlank: true,
  };
}

describe("mutation and construction validation parity", () => {
  it("atomically expands ordinary writes beyond a 4x4 effective grid", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(engine);

    expect(engine.writeCells([{
      kind: "input",
      sheetId,
      row: 4,
      col: 0,
      input: "outside",
    }])).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 4, 0)?.input).toBe("outside");
    expect(engine.getSheetGridSize(sheetId)).toEqual({ rows: 5, cols: 4 });

    const beforeHostile = engine.createWorkbookDocument();
    const revision = engine.getRuntimeRevision();

    for (const hostile of [
      { sheetId, row: Number.MAX_SAFE_INTEGER, col: 0 },
      { sheetId: "missing-sheet", row: 0, col: 0 },
    ]) {
      expect(() => engine.writeCells([
        { kind: "input", sheetId, row: 0, col: 0, input: "must-not-commit" },
        { kind: "input", ...hostile, input: "hostile" },
      ])).toThrow();
      expect(engine.createWorkbookDocument()).toEqual(beforeHostile);
      expect(engine.getRuntimeRevision()).toBe(revision);
    }

    expect(engine.setCellInput(sheetId, 3, 3, "boundary")).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 3, 3)?.input).toBe("boundary");
    expect(engine.getSheetGridSize(sheetId)).toEqual({ rows: 5, cols: 4 });
    expect(engine.setCellInput(sheetId, 5, 4, "direct expansion")).toEqual({ ok: true });
    expect(engine.getSheetGridSize(sheetId)).toEqual({ rows: 6, cols: 5 });

    const document = engine.createWorkbookDocument();
    const restored = SpreadsheetEngine.fromDocument(document, { persistence: null });
    expect(restored.createWorkbookDocument()).toEqual(document);
    expect(restored.getCellData(sheetId, 3, 3)?.input).toBe("boundary");
    expect(restored.getCellData(sheetId, 5, 4)?.input).toBe("direct expansion");
  });

  it("plans multi-sheet write expansion atomically", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const firstId = firstSheetId(engine);
    const secondId = engine.addSheet();
    expect(secondId).not.toBeNull();
    const beforeHostile = engine.createWorkbookDocument();
    const revision = engine.getRuntimeRevision();

    expect(() => engine.writeCells([
      { kind: "input", sheetId: firstId, row: 6, col: 0, input: "first" },
      { kind: "input", sheetId: secondId!, row: 0, col: 7, input: "second" },
      {
        kind: "input",
        sheetId: secondId!,
        row: Number.MAX_SAFE_INTEGER,
        col: 0,
        input: "hostile",
      },
    ])).toThrow();
    expect(engine.createWorkbookDocument()).toEqual(beforeHostile);
    expect(engine.getRuntimeRevision()).toBe(revision);

    expect(engine.writeCells([
      { kind: "input", sheetId: firstId, row: 6, col: 0, input: "first" },
      { kind: "input", sheetId: secondId!, row: 0, col: 7, input: "second" },
    ])).toEqual({ ok: true });
    expect(engine.getSheetGridSize(firstId)).toEqual({ rows: 7, cols: 4 });
    expect(engine.getSheetGridSize(secondId!)).toEqual({ rows: 4, cols: 8 });
    expect(engine.getCellData(firstId, 6, 0)?.input).toBe("first");
    expect(engine.getCellData(secondId!, 0, 7)?.input).toBe("second");

    const document = engine.createWorkbookDocument();
    expect(SpreadsheetEngine.fromDocument(document, { persistence: null })
      .createWorkbookDocument()).toEqual(document);
  });

  it("accepts only the exact deleted-range DV compatibility marker across mutation gates", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(engine);
    const before = engine.createWorkbookDocument();
    const malformedBrokenValues = [
      { code: "bogus" },
      "deletedRange",
      { code: "deletedRange", extra: true },
    ];

    for (const broken of malformedBrokenValues) {
      const rule = rangeListRule(broken);
      expect(engine.addListDataValidationRule(sheetId, {
        ranges: rule.ranges,
        source: rule.condition.kind === "list"
          ? rule.condition.source
          : { kind: "literal", values: ["unreachable"] },
      })).toBeNull();
      expect(engine.replaceDataValidationRules(sheetId, rule.ranges, [rule]))
        .toBe(false);
      expect(engine.replaceDataValidationRangeBundle({
        target: { sheetId, ranges: rule.ranges, rules: [rule] },
      })).toBe(false);
      expect(engine.writeRangeFill(sheetId, [], metadataPlan(rule))).toEqual({
        ok: true,
        changed: false,
        changedCount: 0,
      });
      expect(engine.createWorkbookDocument()).toEqual(before);
    }

    const exactBroken = rangeListRule({ code: "deletedRange" });
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: exactBroken.ranges,
      source: exactBroken.condition.kind === "list"
        ? exactBroken.condition.source
        : { kind: "literal", values: ["unreachable"] },
    })).toBe("dv-1");
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      source: {
        kind: "range",
        sheetId,
        range: { start: { row: 3, col: 3 }, end: { row: 3, col: 3 } },
      },
    })).toBe("dv-2");
    expect(() => SpreadsheetEngine.fromDocument(
      engine.createWorkbookDocument(),
      { persistence: null },
    )).not.toThrow();
  });

  it("rejects hostile chart references before publication and preserves the next id", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(engine);
    engine.setCellInput(sheetId, 0, 0, "Header");
    engine.setCellInput(sheetId, 1, 0, "1");
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 0 },
    }, { name: "Values" });
    expect(table).not.toBeNull();

    const hostileCharts: ChartSheetObjectSpec[] = [
      {
        source: {
          kind: "range",
          sheetId: "missing-sheet",
          range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
          orientation: "columns",
        },
      },
      {
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 4, col: 0 } },
          orientation: "columns",
        },
      },
      { source: { kind: "table", tableId: "missing-table", orientation: "columns" } },
      {
        source: {
          kind: "table",
          tableId: table!.id,
          columnIds: ["missing-column"],
          orientation: "columns",
        },
      },
      { source: { kind: "namedRange", name: "MissingName", orientation: "columns" } },
      {
        categorySource: {
          sheetId,
          range: { start: { row: 0, col: 4 }, end: { row: 1, col: 4 } },
        },
      },
      {
        series: [{
          valuesSource: {
            sheetId: "missing-sheet",
            range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
          },
        }],
      },
      {
        series: [{
          nameSource: { sheetId, cell: { row: 4, col: 0 } },
          valuesSource: {
            sheetId,
            range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
          },
        }],
      },
      { titleOptions: { source: { sheetId, cell: { row: 0, col: 4 } } } },
      {
        axes: {
          primaryValue: {
            title: { source: { sheetId: "missing-sheet", cell: { row: 0, col: 0 } } },
          },
        },
      },
      {
        pivotChart: true,
        source: {
          kind: "pivotTableResult",
          pivotTableId: "missing-pivot-table",
          orientation: "columns",
        },
      },
    ];

    for (const chart of hostileCharts) {
      expect(engine.createChartSheetObject(sheetId, { anchor: anchor(), chart }))
        .toBeNull();
    }
    expect(engine.getSheetObjects()).toEqual([]);

    const ordinaryUnresolvedPivot = engine.createChartSheetObject(sheetId, {
      anchor: anchor(),
      chart: {
        source: {
          kind: "pivotTableResult",
          pivotTableId: "unresolved-ordinary-source",
          orientation: "columns",
        },
      },
    });
    expect(ordinaryUnresolvedPivot?.id).toBe("sheet-object-1");
    expect(() => SpreadsheetEngine.fromDocument(
      engine.createWorkbookDocument(),
      { persistence: null },
    )).not.toThrow();
  });

  it("rejects hostile chart source and nested-reference updates atomically", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(engine);
    engine.setCellInput(sheetId, 0, 0, "Header");
    engine.setCellInput(sheetId, 1, 0, "1");
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 0 },
    }, { name: "Values" });
    expect(table).not.toBeNull();
    const chart = engine.createChartSheetObject(sheetId, {
      anchor: anchor(),
      chart: {
        source: {
          kind: "range",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
          orientation: "columns",
        },
      },
    });
    expect(chart).not.toBeNull();
    const before = engine.createWorkbookDocument();

    const hostileSources = [
      {
        kind: "range" as const,
        sheetId: "missing-sheet",
        range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
        orientation: "columns" as const,
      },
      {
        kind: "range" as const,
        sheetId,
        range: { start: { row: 0, col: 0 }, end: { row: 4, col: 0 } },
        orientation: "columns" as const,
      },
      { kind: "table" as const, tableId: "missing-table", orientation: "columns" as const },
      {
        kind: "table" as const,
        tableId: table!.id,
        columnIds: ["missing-column"],
        orientation: "columns" as const,
      },
      { kind: "namedRange" as const, name: "MissingName", orientation: "columns" as const },
    ];
    for (const source of hostileSources) {
      expect(engine.updateChartSource(chart!.id, source)).toBeNull();
    }
    const hostileNestedSpecs: ChartSheetObjectSpec[] = [
      {
        categorySource: {
          sheetId,
          range: { start: { row: 0, col: 4 }, end: { row: 1, col: 4 } },
        },
      },
      {
        series: [{
          valuesSource: {
            sheetId,
            range: { start: { row: 0, col: 4 }, end: { row: 1, col: 4 } },
          },
        }],
      },
      {
        series: [{
          nameSource: { sheetId: "missing-sheet", cell: { row: 0, col: 0 } },
          valuesSource: {
            sheetId,
            range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
          },
        }],
      },
      { titleOptions: { source: { sheetId: "missing-sheet", cell: { row: 0, col: 0 } } } },
      {
        axes: {
          primaryValue: {
            title: { source: { sheetId, cell: { row: 0, col: 4 } } },
          },
        },
      },
      {
        pivotChart: true,
        source: {
          kind: "pivotTableResult",
          pivotTableId: "missing-pivot-table",
          orientation: "columns",
        },
      },
    ];
    for (const spec of hostileNestedSpecs) {
      expect(engine.updateChartSpec(chart!.id, spec)).toBeNull();
    }
    expect(engine.createWorkbookDocument()).toEqual(before);

    expect(engine.updateChartSource(chart!.id, {
      kind: "pivotTableResult",
      pivotTableId: "unresolved-ordinary-source",
      orientation: "rows",
    })?.chart?.source).toMatchObject({
      kind: "pivotTableResult",
      pivotTableId: "unresolved-ordinary-source",
    });
    expect(() => SpreadsheetEngine.fromDocument(
      engine.createWorkbookDocument(),
      { persistence: null },
    )).not.toThrow();
  });

  it("validates direct formula anchors against the target effective grid", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(engine);
    const ranges = [{ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }];
    const before = engine.createWorkbookDocument();

    expect(engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges,
      formula: "=A1>0",
      formulaAnchor: { row: 4, col: 0 },
    })).toBeNull();
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges,
      mode: "decimal",
      operator: "greaterThan",
      operand: { kind: "formula", formula: "=A1" },
      formulaAnchor: { row: 0, col: 4 },
    })).toBeNull();
    expect(engine.createWorkbookDocument()).toEqual(before);

    expect(engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges,
      formula: "=A1>0",
      formulaAnchor: { row: 3, col: 3 },
    })).toBe("dv-1");
    expect(() => SpreadsheetEngine.fromDocument(
      engine.createWorkbookDocument(),
      { persistence: null },
    )).not.toThrow();
  });

  it("rejects out-of-grid anchors through replace before reserving an id", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(engine);
    const targetRanges = [{ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }];
    const before = engine.createWorkbookDocument();

    expect(engine.replaceDataValidationRules(
      sheetId,
      targetRanges,
      [customFormulaRule({ row: 4, col: 0 })],
    )).toBe(false);
    expect(engine.createWorkbookDocument()).toEqual(before);
    expect(engine.replaceDataValidationRules(
      sheetId,
      targetRanges,
      [customFormulaRule({ row: 3, col: 3 })],
    )).toBe(true);
    expect(engine.getDataValidationRules(sheetId)[0]?.id).toBe("dv-1");
  });

  it("rejects out-of-grid anchors through copy-bundle replacement before reserving an id", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(engine);
    const before = engine.createWorkbookDocument();

    expect(engine.replaceDataValidationRangeBundle({
      target: {
        sheetId,
        ranges: customFormulaRule({ row: 4, col: 0 }).ranges,
        rules: [customFormulaRule({ row: 4, col: 0 })],
      },
    })).toBe(false);
    expect(engine.createWorkbookDocument()).toEqual(before);
    const valid = customFormulaRule({ row: 3, col: 3 });
    expect(engine.replaceDataValidationRangeBundle({
      target: { sheetId, ranges: valid.ranges, rules: [valid] },
    })).toBe(true);
    expect(engine.getDataValidationRules(sheetId)[0]?.id).toBe("dv-1");
  });

  it("rejects out-of-grid anchors through range fill before reserving an id", () => {
    const engine = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(engine);
    const before = engine.createWorkbookDocument();

    expect(engine.writeRangeFill(
      sheetId,
      [],
      metadataPlan(customFormulaRule({ row: 4, col: 0 })),
    )).toEqual({ ok: true, changed: false, changedCount: 0 });
    expect(engine.createWorkbookDocument()).toEqual(before);
    expect(engine.writeRangeFill(
      sheetId,
      [],
      metadataPlan(customFormulaRule({ row: 3, col: 3 })),
    )).toMatchObject({ ok: true, changed: true });
    expect(engine.getDataValidationRules(sheetId)[0]?.id).toBe("dv-1");
  });

  it("preflights duplicate offsets before consuming the next sheet-object id", () => {
    const source = new SpreadsheetEngine({ rows: 4, cols: 4, persistence: null });
    const sheetId = firstSheetId(source);
    const object = source.createChartSheetObject(sheetId, { anchor: anchor() });
    expect(object?.id).toBe("sheet-object-1");
    const document = source.createWorkbookDocument();
    document.sheetObjects![object!.id]!.anchor.offsetX = Number.MAX_SAFE_INTEGER - 12;
    document.sheetObjects![object!.id]!.anchor.offsetY = Number.MAX_SAFE_INTEGER - 12;
    const engine = SpreadsheetEngine.fromDocument(document, { persistence: null });
    const before = engine.createWorkbookDocument();

    expect(engine.duplicateSheetObject(object!.id)).toBeNull();
    expect(engine.createWorkbookDocument()).toEqual(before);
    expect(engine.updateSheetObjectAnchor(object!.id, anchor())).not.toBeNull();
    const duplicate = engine.duplicateSheetObject(object!.id);
    expect(duplicate).toMatchObject({
      id: "sheet-object-2",
      anchor: { offsetX: 24, offsetY: 24 },
    });
    expect(() => SpreadsheetEngine.fromDocument(
      engine.createWorkbookDocument(),
      { persistence: null },
    )).not.toThrow();
  });
});
