import { describe, expect, it } from "vitest";
import type { ChartRangeReference } from "@msheet/core/types";
import { SpreadsheetEngine } from "../SpreadsheetEngine";

function range(
  sheetId: string,
  startRow: number,
  startCol: number,
  endRow: number,
  endCol: number,
): ChartRangeReference {
  return {
    range: {
      start: { row: startRow, col: startCol },
      end: { row: endRow, col: endCol },
    },
    sheetId,
  };
}

describe("Bubble durable definitions", () => {
  it("exposes unfiltered inferred role ranges independently from rendering", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 10 });
    const sheetId = engine.getState().sheetOrder[0]!;
    for (const [row, col, input] of [
      [0, 0, "Label"], [0, 1, "X"], [0, 2, "Y"], [0, 3, "Size"],
      [1, 0, "A"], [1, 1, "1"], [1, 2, "10"], [1, 3, "100"],
      [2, 0, "B"], [2, 1, "2"], [2, 2, "20"], [2, 3, "200"],
    ] as const) engine.setCellInput(sheetId, row, col, input);
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        dataOptions: { includeHiddenRows: false },
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 3 } },
          sheetId,
        },
        type: "bubble",
      },
    });

    expect(engine.hideRows(sheetId, 1, 2)).toBe(true);
    expect(engine.getResolvedChartData(object!.id)?.series).toEqual([]);
    expect(engine.getResolvedBubbleChartDefinition(object!.id)).toMatchObject({
      mode: "implicit",
      series: [{
        sourceIndex: 1,
        roles: {
          size: { origin: { kind: "range", reference: range(sheetId, 1, 3, 2, 3) } },
          x: { origin: { kind: "range", reference: range(sheetId, 1, 1, 2, 1) } },
          y: { origin: { kind: "range", reference: range(sheetId, 1, 2, 2, 2) } },
        },
      }],
    });
  });

  it("derives all three roles from a headerless implicit source", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 10 });
    const sheetId = engine.getState().sheetOrder[0]!;
    for (const [row, col, input] of [
      [1, 1, "1"], [1, 2, "10"], [1, 3, "25"],
      [2, 1, "2"], [2, 2, "20"], [2, 3, "100"],
      [3, 1, "3"], [3, 2, "30"], [3, 3, "225"],
    ] as const) engine.setCellInput(sheetId, row, col, input);
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 1, col: 1 }, end: { row: 3, col: 3 } },
          sheetId,
        },
        type: "bubble",
      },
    });

    expect(engine.getResolvedBubbleChartDefinition(object!.id)).toMatchObject({
      categories: { origin: "ordinal" },
      mode: "implicit",
      series: [{
        nameOrigin: { kind: "fallback" },
        roles: {
          size: { origin: { kind: "range", reference: range(sheetId, 1, 3, 3, 3) } },
          x: { origin: { kind: "range", reference: range(sheetId, 1, 1, 3, 1) } },
          y: { origin: { kind: "range", reference: range(sheetId, 1, 2, 3, 2) } },
        },
      }],
    });
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["1", "2", "3"],
      series: [{
        bubbleSizes: [25, 100, 225],
        name: "Series 1",
        values: [10, 20, 30],
        xValues: [1, 2, 3],
      }],
    });
    expect(engine.getResolvedChartData(object!.id)?.series[0]?.label)
      .toBeUndefined();
  });

  it.each([
    {
      orientation: "columns" as const,
      cells: [
        [1, 1, "Alpha"], [1, 2, "not-a-number"], [1, 3, "10"], [1, 4, "25"],
        [2, 1, "Beta"], [2, 2, "2"], [2, 3, "20"], [2, 4, "100"],
        [3, 1, "Gamma"], [3, 2, "3"], [3, 3, "30"], [3, 4, "225"],
      ] as const,
      sourceRange: { start: { row: 1, col: 1 }, end: { row: 3, col: 4 } },
      expectedRoles: {
        size: { start: { row: 1, col: 4 }, end: { row: 3, col: 4 } },
        x: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
        y: { start: { row: 1, col: 3 }, end: { row: 3, col: 3 } },
      },
      expectedValues: {
        size: [25, 100, 225],
        x: [null, 2, 3],
        y: [10, 20, 30],
      },
    },
    {
      orientation: "rows" as const,
      cells: [
        [1, 1, "Alpha"], [1, 2, "Beta"], [1, 3, "Gamma"],
        [2, 1, "1"], [2, 2, "2"], [2, 3, "3"],
        [3, 1, ""], [3, 2, "20"], [3, 3, "30"],
        [4, 1, "25"], [4, 2, "100"], [4, 3, "225"],
      ] as const,
      sourceRange: { start: { row: 1, col: 1 }, end: { row: 4, col: 3 } },
      expectedRoles: {
        size: { start: { row: 4, col: 1 }, end: { row: 4, col: 3 } },
        x: { start: { row: 2, col: 1 }, end: { row: 2, col: 3 } },
        y: { start: { row: 3, col: 1 }, end: { row: 3, col: 3 } },
      },
      expectedValues: {
        size: [25, 100, 225],
        x: [1, 2, 3],
        y: [null, 20, 30],
      },
    },
  ])("keeps every point in a headerless labelled $orientation layout", ({
    cells,
    expectedRoles,
    expectedValues,
    orientation,
    sourceRange,
  }) => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 10 });
    const sheetId = engine.getState().sheetOrder[0]!;
    for (const [row, col, input] of cells) {
      engine.setCellInput(sheetId, row, col, input);
    }
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 6 } },
      chart: {
        source: { kind: "range", orientation, range: sourceRange, sheetId },
        type: "bubble",
      },
    });

    expect(engine.getResolvedBubbleChartDefinition(object!.id)).toMatchObject({
      categories: {
        labels: [{ text: "Alpha" }, { text: "Beta" }, { text: "Gamma" }],
        origin: "source",
      },
      mode: "implicit",
      series: [{
        name: "Series 1",
        nameOrigin: { kind: "fallback" },
        roles: {
          size: {
            origin: { kind: "range", reference: { range: expectedRoles.size, sheetId } },
            values: expectedValues.size,
          },
          x: {
            origin: { kind: "range", reference: { range: expectedRoles.x, sheetId } },
            values: expectedValues.x,
          },
          y: {
            origin: { kind: "range", reference: { range: expectedRoles.y, sheetId } },
            values: expectedValues.y,
          },
        },
      }],
    });
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["Alpha", "Beta", "Gamma"],
      series: [{
        bubbleSizes: expectedValues.size,
        name: "Series 1",
        values: expectedValues.y,
        xValues: expectedValues.x,
      }],
    });
    expect(engine.getResolvedChartData(object!.id)?.series[0]?.label)
      .toBeUndefined();
  });

  it("retains incomplete explicit roles and literal-name precedence", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 10 });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Cell name");
    engine.setCellInput(sheetId, 1, 1, "1");
    engine.setCellInput(sheetId, 2, 1, "2");
    const xValuesSource = range(sheetId, 1, 1, 2, 1);
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        series: [{
          name: "Literal name",
          nameSource: { cell: { row: 0, col: 0 }, sheetId },
          xValuesSource,
        }],
        type: "bubble",
      },
    });

    expect(engine.getResolvedBubbleChartDefinition(object!.id)).toMatchObject({
      mode: "explicit",
      series: [{
        name: "Literal name",
        nameOrigin: { kind: "literal" },
        roles: {
          x: { origin: { kind: "range", reference: xValuesSource } },
        },
      }],
    });
    expect(engine.getResolvedBubbleChartDefinition(object!.id)?.series[0]?.roles.y)
      .toBeUndefined();
  });

  it("retains source labels when explicit Y and sourceIndex coexist", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 10 });
    const sourceSheetId = engine.getState().sheetOrder[0]!;
    const roleSheetId = engine.addSheet();
    for (const [row, col, input] of [
      [0, 0, "Label"], [0, 1, "X"], [0, 2, "Y"], [0, 3, "Size"],
      [1, 0, "A"], [1, 1, "1"], [1, 2, "10"], [1, 3, "100"],
      [2, 0, "B"], [2, 1, "2"], [2, 2, "20"], [2, 3, "200"],
    ] as const) engine.setCellInput(sourceSheetId, row, col, input);
    for (const [row, col, input] of [
      [0, 0, "1"], [1, 0, "2"],
      [0, 1, "70"], [1, 1, "80"],
      [0, 2, "100"], [1, 2, "200"],
    ] as const) engine.setCellInput(roleSheetId, row, col, input);
    const object = engine.createChartSheetObject(sourceSheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        series: [{
          bubbleSizeSource: range(roleSheetId, 0, 2, 1, 2),
          sourceIndex: 1,
          valuesSource: range(roleSheetId, 0, 1, 1, 1),
          xValuesSource: range(roleSheetId, 0, 0, 1, 0),
        }],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 3 } },
          sheetId: sourceSheetId,
        },
        type: "bubble",
      },
    });

    expect(engine.getResolvedBubbleChartDefinition(object!.id)).toMatchObject({
      categories: { labels: [{ text: "A" }, { text: "B" }], origin: "source" },
      configuredSourceIndexes: [0, 1, 2],
      series: [{
        name: "Y",
        nameOrigin: {
          kind: "sourceLabel",
          reference: { cell: { row: 0, col: 2 }, sheetId: sourceSheetId },
          sourceIndex: 1,
        },
        roles: {
          y: {
            origin: { kind: "range", reference: range(roleSheetId, 0, 1, 1, 1) },
            values: [70, 80],
          },
        },
        sourceIndex: 1,
      }],
    });
    expect(engine.getResolvedChartData(object!.id)).toMatchObject({
      categories: ["A", "B"],
      series: [{ name: "Y", sourceIndex: 1, values: [70, 80] }],
    });
  });
});
