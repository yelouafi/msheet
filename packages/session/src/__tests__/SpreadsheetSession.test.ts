import { beforeEach, describe, expect, it } from "vitest";
import type { CellValue } from "@msheet/core/types";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import { SpreadsheetEngine } from "@msheet/workbook";
import {
  materializeFormulaResult,
  type FormulaResult,
} from "@msheet/formula/reference-value";
import { SpreadsheetSession } from "../SpreadsheetSession";
import {
  DISPLAY_FORMAT_PERCENT_VALUE,
  getCurrencyDisplayFormatValue,
} from "../display-format-menu";

function createHarness(
  locale?: string,
  dateOrderPreference?: "browser" | "dmy" | "mdy" | "ymd",
) {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows: 20,
    cols: 10,
    locale,
    dateOrderPreference,
  });
  const session = new SpreadsheetSession(engine);
  return { engine, session };
}

function activeSheetId(session: SpreadsheetSession) {
  return session.getState().activeSheetId;
}

function unwrapCellValue(value: CellValue | FormulaResult): string | number | boolean | null | object {
  value = materializeFormulaResult(value);
  return isNumericValue(value) ? numericToApproxNumber(value) : value;
}

function cellValue(
  engine: SpreadsheetEngine,
  session: SpreadsheetSession,
  row: number,
  col: number,
) {
  return unwrapCellValue(
    engine.getCellData(activeSheetId(session), row, col)?.value ?? null,
  );
}

describe("SpreadsheetSession package", () => {
  let engine: SpreadsheetEngine;
  let session: SpreadsheetSession;

  beforeEach(() => {
    ({ engine, session } = createHarness());
  });

  it("exposes sheet-object commands and read models through the session", () => {
    session.selection.setActiveCell({ row: 3, col: 2 });

    const object = session.sheetObjects.createChartObject();
    expect(object).toMatchObject({
      kind: "chart",
      sheetId: activeSheetId(session),
      anchor: {
        cell: { row: 3, col: 2 },
        offsetX: 12,
        offsetY: 12,
      },
    });
    expect(session.sheetObjects.getReadModel()).toMatchObject({
      selectedObjectId: object!.id,
      objects: [expect.objectContaining({ id: object!.id })],
    });

    expect(session.sheetObjects.dispatchCommand({
      kind: "updateSheetObjectAnchor",
      objectId: object!.id,
      anchor: {
        ...object!.anchor,
        offsetX: 48,
        width: 512,
      },
    })).toBe(true);
    expect(engine.getSheetObject(object!.id)?.anchor).toMatchObject({
      offsetX: 48,
      width: 512,
    });

    expect(session.sheetObjects.dispatchCommand({
      kind: "duplicateSheetObject",
      objectId: object!.id,
    })).toBe(true);
    const duplicatedId = session.getState().selectedSheetObjectId;
    expect(duplicatedId).not.toBeNull();
    expect(duplicatedId).not.toBe(object!.id);
    expect(session.sheetObjects.getReadModel().objects).toHaveLength(2);

    expect(session.sheetObjects.dispatchCommand({
      kind: "deleteSheetObject",
      objectId: duplicatedId!,
    })).toBe(true);
    expect(session.sheetObjects.getReadModel().objects.map((candidate) => candidate.id)).toEqual([
      object!.id,
    ]);

    session.undo();
    expect(session.sheetObjects.getReadModel().objects).toHaveLength(2);
    session.redo();
    expect(session.sheetObjects.getReadModel().objects.map((candidate) => candidate.id)).toEqual([
      object!.id,
    ]);
  });

  it("creates range-backed chart objects from the current selection", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Month");
    engine.setCellInput(sheetId, 0, 1, "Revenue");
    engine.setCellInput(sheetId, 0, 2, "Cost");
    engine.setCellInput(sheetId, 1, 0, "Jan");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 1, 2, "4");
    engine.setCellInput(sheetId, 2, 0, "Feb");
    engine.setCellInput(sheetId, 2, 1, "15");
    engine.setCellInput(sheetId, 2, 2, "6");
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });

    const object = session.sheetObjects.createChartFromSelection();

    expect(object).toMatchObject({
      kind: "chart",
      sheetId,
      chart: {
        source: {
          kind: "range",
          sheetId,
          range: {
            start: { row: 0, col: 0 },
            end: { row: 2, col: 2 },
          },
          orientation: "columns",
        },
        type: "column",
      },
    });
    expect(session.sheetObjects.getReadModel()).toMatchObject({
      selectedObjectId: object!.id,
      chartDataByObjectId: {
        [object!.id]: {
          categories: [{text: "Jan"}, {text: "Feb"}],
          series: [
            {name: "Revenue", points: [{"y": {"numericValue": 10}}, {"y": {"numericValue": 15}}]},
            {name: "Cost", points: [{"y": {"numericValue": 4}}, {"y": {"numericValue": 6}}]},
          ],
        },
      },
    });
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      activeSheetId: sheetId,
      categoryCount: 2,
      chartType: "column",
      chartTypes: ["column", "bar", "line", "area", "pie", "doughnut", "scatter", "bubble"],
      customColors: [],
      dataMapping: {
        hasCategoryLabels: true,
        hasSeriesLabels: true,
        valueRange: {
          start: { row: 1, col: 1 },
          end: { row: 2, col: 2 },
        },
      },
      objectId: object!.id,
      series: [
        { color: "#4285f4", index: 0, name: "Revenue" },
        { color: "#34a853", index: 1, name: "Cost" },
      ],
      seriesCount: 2,
      showLegend: true,
      sourceOrientation: "columns",
      sourceRangeText: "A1:C3",
      sourceSheetId: sheetId,
      title: "Chart 1",
    });

    engine.setCellInput(sheetId, 2, 1, "24");

    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object!.id]?.series[0]?.points.map(point => point.y.numericValue))
      .toEqual([10, 24]);

    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartSourceOrientation",
      objectId: object!.id,
      orientation: "rows",
    })).toBe(true);
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      sourceOrientation: "rows",
      categoryCount: 2,
      seriesCount: 2,
    });
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object!.id]).toMatchObject({
      categories: [{text: "Revenue"}, {text: "Cost"}],
      series: [
        {name: "Jan", points: [{"y": {"numericValue": 10}}, {"y": {"numericValue": 4}}]},
        {name: "Feb", points: [{"y": {"numericValue": 24}}, {"y": {"numericValue": 6}}]},
      ],
    });

    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartTitle",
      objectId: object!.id,
      title: "Sales Mix",
    })).toBe(true);
    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartLegendVisible",
      objectId: object!.id,
      visible: false,
    })).toBe(true);
    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartType",
      objectId: object!.id,
      chartType: "bar",
    })).toBe(true);
    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartSeriesColor",
      objectId: object!.id,
      seriesIndex: 1,
      color: "#ABC",
    })).toBe(true);
    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartSeriesStyle",
      objectId: object!.id,
      seriesIndex: 1,
      style: {
        fill: { color: "#FF8800", transparency: 0.35 },
        line: {
          color: "#7C3AED",
          dash: "dashDot",
          transparency: 0.25,
          width: 4,
        },
        marker: {
          fill: { color: "#FBBC04", transparency: 0.1 },
          line: { color: "#111827", width: 2 },
          shape: "diamond",
          size: 14,
        },
      },
    })).toBe(true);
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      chartType: "bar",
      series: [
        { color: "#4285f4", index: 0, name: "Jan" },
        {
          color: "#aabbcc",
          index: 1,
          name: "Feb",
          style: {
            fill: { color: "#ff8800", transparency: 0.35 },
            line: {
              color: "#7c3aed",
              dash: "dashDot",
              transparency: 0.25,
              width: 4,
            },
            marker: {
              fill: { color: "#fbbc04", transparency: 0.1 },
              line: { color: "#111827", width: 2 },
              shape: "diamond",
              size: 14,
            },
          },
        },
      ],
      title: "Sales Mix",
      showLegend: false,
    });
    expect(engine.getSheetObject(object!.id)?.chart).toMatchObject({
      type: "bar",
      title: "Sales Mix",
      showLegend: false,
      series: [
        { sourceIndex: 0 },
        {
          color: "#aabbcc",
          sourceIndex: 1,
          style: {
            fill: { color: "#ff8800", transparency: 0.35 },
            line: {
              color: "#7c3aed",
              dash: "dashDot",
              transparency: 0.25,
              width: 4,
            },
            marker: {
              fill: { color: "#fbbc04", transparency: 0.1 },
              line: { color: "#111827", width: 2 },
              shape: "diamond",
              size: 14,
            },
          },
        },
      ],
      seriesStyles: undefined,
    });
    expect(session.sheetObjects.getChartEditorReadModel()?.series).toMatchObject([
      { color: "#4285f4", name: "Jan" },
      { color: "#aabbcc", name: "Feb" },
    ]);
    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartSeriesColor",
      objectId: object!.id,
      seriesIndex: 1,
      color: undefined,
    })).toBe(true);
    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartSeriesStyle",
      objectId: object!.id,
      seriesIndex: 1,
      style: undefined,
    })).toBe(true);
    expect(engine.getSheetObject(object!.id)?.chart?.seriesStyles).toBeUndefined();

    const nextSourceRange = session.sheetObjects.parseChartSourceRangeText("A1:B3");
    expect(nextSourceRange).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
    });
    expect(session.sheetObjects.formatChartSourceRange(nextSourceRange!)).toBe("A1:B3");
    expect(session.sheetObjects.parseChartSourceRangeText("A1; B1")).toBeNull();
    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartSourceRange",
      objectId: object!.id,
      range: nextSourceRange!,
    })).toBe(true);
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      sourceRangeText: "A1:B3",
      sourceOrientation: "rows",
    });
    expect(engine.getSheetObject(object!.id)?.chart?.source).toMatchObject({
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
      orientation: "rows",
    });
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object!.id]).toMatchObject({
      categories: [{text: "Revenue"}],
      series: [
        {name: "Jan", points: [{"y": {"numericValue": 10}}]},
        {name: "Feb", points: [{"y": {"numericValue": 24}}]},
      ],
    });

    const highlightRefs = session.sheetObjects.getChartSourceHighlightRefs([
      { range: nextSourceRange!, sheetId },
      { color: "#34a853", range: { start: { row: 0, col: 4 }, end: { row: 2, col: 4 } }, sheetId },
    ]);
    expect(highlightRefs).toHaveLength(2);
    expect(highlightRefs[0]).toMatchObject({
      color: "#1a73e8",
      label: "A1:B3",
      sheet: "Sheet1",
    });
    expect(highlightRefs[0]?.cells).toHaveLength(6);
    expect(highlightRefs[1]).toMatchObject({
      color: "#34a853",
      label: "E1:E3",
      sheet: "Sheet1",
    });
    expect(session.referenceHighlights.dispatch({
      kind: "setReferenceHighlightSource",
      source: {
        kind: "chartSource",
        lineStyle: "solid",
        ranges: [
          { range: nextSourceRange!, sheetId },
          { color: "#34a853", range: { start: { row: 0, col: 4 }, end: { row: 2, col: 4 } }, sheetId },
        ],
      },
    })).toBe(true);
    expect(session.grid.getActiveReferenceHighlights()).toMatchObject([
      { color: "#1a73e8", label: "A1:B3", lineStyle: "solid" },
      { color: "#34a853", label: "E1:E3", lineStyle: "solid" },
    ]);
    expect(session.referenceHighlights.dispatch({
      kind: "setReferenceHighlightSource",
      source: {
        kind: "chartSource",
        ranges: [{ range: nextSourceRange!, sheetId }],
        suppressSelectionOverlay: true,
      },
    })).toBe(true);
    expect(session.grid.getActiveReferenceHighlights()[0]).toMatchObject({
      label: "A1:B3",
      lineStyle: "dashed",
      suppressSelectionOverlay: true,
    });
  });

  it("edits per-category slice colors on circular charts", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Month");
    engine.setCellInput(sheetId, 0, 1, "Revenue");
    engine.setCellInput(sheetId, 1, 0, "Jan");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Feb");
    engine.setCellInput(sheetId, 2, 1, "15");
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });

    const object = session.sheetObjects.createChartFromSelection();
    expect(object).not.toBeNull();

    // Category color entries only surface for circular chart types.
    expect(session.sheetObjects.getChartEditorReadModel()?.categoryItems).toEqual([]);
    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartType",
      objectId: object!.id,
      chartType: "pie",
    })).toBe(true);
    expect(session.sheetObjects.getChartEditorReadModel()?.categoryItems).toEqual([
      { color: "#4285f4", index: 0, name: "Jan" },
      { color: "#34a853", index: 1, name: "Feb" },
    ]);

    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartCategoryColor",
      objectId: object!.id,
      categoryIndex: 1,
      color: "#ABC",
    })).toBe(true);
    expect(engine.getSheetObject(object!.id)?.chart?.categoryStyles).toEqual([
      {},
      { color: "#aabbcc" },
    ]);
    expect(session.sheetObjects.getChartEditorReadModel()?.categoryItems).toEqual([
      { color: "#4285f4", index: 0, name: "Jan" },
      { color: "#aabbcc", index: 1, name: "Feb" },
    ]);
    // Invalid targets are rejected without touching the spec.
    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartCategoryColor",
      objectId: object!.id,
      categoryIndex: 5,
      color: "#aabbcc",
    })).toBe(false);
    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartCategoryColor",
      objectId: object!.id,
      categoryIndex: 0,
      color: "not-a-color",
    })).toBe(false);

    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartCategoryColor",
      objectId: object!.id,
      categoryIndex: 1,
      color: undefined,
    })).toBe(true);
    expect(engine.getSheetObject(object!.id)?.chart?.categoryStyles).toBeUndefined();
    expect(session.sheetObjects.getChartEditorReadModel()?.categoryItems).toEqual([
      { color: "#4285f4", index: 0, name: "Jan" },
      { color: "#34a853", index: 1, name: "Feb" },
    ]);
  });

  it("picks smart chart defaults from the selection shape", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Month");
    engine.setCellInput(sheetId, 0, 1, "Jan");
    engine.setCellInput(sheetId, 0, 2, "Feb");
    engine.setCellInput(sheetId, 0, 3, "Mar");
    engine.setCellInput(sheetId, 1, 0, "Revenue");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 1, 2, "15");
    engine.setCellInput(sheetId, 1, 3, "20");

    // A range wider than tall plots rows as series.
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 3 });
    const wide = session.sheetObjects.createChartFromSelection();
    expect(wide?.chart?.source).toMatchObject({ orientation: "rows" });

    // A single-cell selection expands to the contiguous data region.
    session.selection.setRange({ row: 1, col: 1 }, { row: 1, col: 1 });
    const expanded = session.sheetObjects.createChartFromSelection();
    expect(expanded?.chart?.source).toMatchObject({
      orientation: "rows",
      range: {
        start: { row: 0, col: 0 },
        end: { row: 1, col: 3 },
      },
    });

    // A single empty cell creates a sourceless chart awaiting a data range.
    session.selection.setRange({ row: 10, col: 6 }, { row: 10, col: 6 });
    const empty = session.sheetObjects.createChartFromSelection();
    expect(empty?.chart?.source).toBeUndefined();
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      objectId: empty!.id,
      sourceRangeText: "",
      sourceSheetId: null,
    });

    // The first source range picked on a sourceless chart also auto-detects
    // orientation; later range changes keep the stored orientation.
    expect(session.sheetObjects.setChartSourceRange(empty!.id, {
      start: { row: 0, col: 0 },
      end: { row: 1, col: 3 },
    })).toMatchObject({
      chart: { source: { orientation: "rows" } },
    });
    expect(session.sheetObjects.setChartSourceRange(empty!.id, {
      start: { row: 0, col: 0 },
      end: { row: 3, col: 1 },
    })).toMatchObject({
      chart: { source: { orientation: "rows" } },
    });

    const otherSheetId = engine.addSheet();
    expect(session.sheetObjects.setChartSourceRange(empty!.id, {
      start: { row: 2, col: 2 },
      end: { row: 5, col: 3 },
    }, otherSheetId)).toMatchObject({
      chart: {
        source: {
          orientation: "rows",
          sheetId: otherSheetId,
        },
      },
    });
  });

  it("edits chart series and category labels as one transaction", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Month");
    engine.setCellInput(sheetId, 0, 1, "Revenue");
    engine.setCellInput(sheetId, 0, 2, "Cost");
    engine.setCellInput(sheetId, 1, 0, "Jan");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 1, 2, "4");
    engine.setCellInput(sheetId, 2, 0, "Feb");
    engine.setCellInput(sheetId, 2, 1, "15");
    engine.setCellInput(sheetId, 2, 2, "6");
    engine.setCellInput(sheetId, 1, 3, "North");
    engine.setCellInput(sheetId, 2, 3, "South");
    engine.setCellInput(sheetId, 0, 4, "Forecast");
    engine.setCellInput(sheetId, 1, 4, "12");
    engine.setCellInput(sheetId, 2, 4, "18");
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 2 });
    const object = session.sheetObjects.createChartFromSelection();

    expect(session.sheetObjects.dispatchCommand({
      categoryRange: {
        start: { row: 1, col: 3 },
        end: { row: 2, col: 3 },
      },
      kind: "setChartDataConfiguration",
      objectId: object!.id,
      series: [
        { color: "#EA4335", name: "Expenses", sourceIndex: 1 },
        { color: "#4285F4", sourceIndex: 0 },
        {
          color: "#7E57C2",
          nameSource: { cell: { row: 0, col: 4 }, sheetId },
          valuesSource: {
            range: { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
            sheetId,
          },
        },
      ],
    })).toBe(true);

    expect(engine.getSheetObject(object!.id)?.chart).toMatchObject({
      categorySource: {
        range: {
          start: { row: 1, col: 3 },
          end: { row: 2, col: 3 },
        },
        sheetId,
      },
      series: [
        { color: "#ea4335", name: "Expenses", sourceIndex: 1 },
        { color: "#4285f4", sourceIndex: 0 },
        {
          color: "#7e57c2",
          nameSource: { cell: { row: 0, col: 4 }, sheetId },
          valuesSource: {
            range: { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
            sheetId,
          },
        },
      ],
    });
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object!.id]).toMatchObject({
      categories: [{text: "North"}, {text: "South"}],
      series: [
        {color: "#ea4335", name: "Expenses", sourceIndex: 1, points: [{"y": {"numericValue": 4}}, {"y": {"numericValue": 6}}]},
        {color: "#4285f4", name: "Revenue", sourceIndex: 0, points: [{"y": {"numericValue": 10}}, {"y": {"numericValue": 15}}]},
        {color: "#7e57c2", name: "Forecast", points: [{"y": {"numericValue": 12}}, {"y": {"numericValue": 18}}]},
      ],
    });
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      categoryRangeText: "D2:D3",
      series: [
        {
          color: "#ea4335",
          index: 0,
          name: "Expenses",
          sourceIndex: 1,
          valuesRangeText: "C2:C3",
        },
        {
          color: "#4285f4",
          index: 1,
          name: "Revenue",
          nameRangeText: "B1",
          sourceIndex: 0,
          valuesRangeText: "B2:B3",
        },
        {
          color: "#7e57c2",
          index: 2,
          name: "Forecast",
          nameRangeText: "E1",
          sourceIndex: null,
          valuesRangeText: "E2:E3",
          valuesSourceOverridden: true,
        },
      ],
    });

    engine.setCellInput(sheetId, 0, 1, "Gross sales");
    expect(session.sheetObjects.getChartEditorReadModel()?.series[1]?.name).toBe("Gross sales");
    engine.setCellInput(sheetId, 0, 4, "Plan");
    expect(session.sheetObjects.getChartEditorReadModel()?.series[2]?.name).toBe("Plan");

    engine.setCellInput(sheetId, 2, 3, "West");
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object!.id]?.categories.map(category => category.text))
      .toEqual(["North", "West"]);

    expect(session.sheetObjects.dispatchCommand({
      categoryRange: {
        start: { row: 3, col: 0 },
        end: { row: 4, col: 1 },
      },
      kind: "setChartDataConfiguration",
      objectId: object!.id,
      series: [{ color: "#ea4335", name: "Expenses", sourceIndex: 1 }],
    })).toBe(false);
    expect(session.sheetObjects.getChartEditorReadModel()?.series).toHaveLength(3);

    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartDataConfiguration",
      objectId: object!.id,
      series: [{ color: "#ea4335", name: "Expenses", sourceIndex: 1 }],
    })).toBe(true);
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      categoryRangeText: "",
      seriesCount: 1,
      series: [{ name: "Expenses", sourceIndex: 1 }],
    });

    session.undo();
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      categoryRangeText: "D2:D3",
      seriesCount: 3,
    });

    session.undo();
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      categoryRangeText: "",
      seriesCount: 2,
      series: [
        { name: "Revenue", sourceIndex: 0 },
        { name: "Cost", sourceIndex: 1 },
      ],
    });
  });

  it("accepts series and category ranges whose length differs from the category count", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Month");
    engine.setCellInput(sheetId, 0, 1, "Revenue");
    engine.setCellInput(sheetId, 1, 0, "Jan");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Feb");
    engine.setCellInput(sheetId, 2, 1, "15");
    engine.setCellInput(sheetId, 1, 3, "North");
    engine.setCellInput(sheetId, 1, 4, "12");
    engine.setCellInput(sheetId, 2, 4, "18");
    engine.setCellInput(sheetId, 3, 4, "25");
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });
    const object = session.sheetObjects.createChartFromSelection();

    // A longer independent series and a shorter category range both apply.
    expect(session.sheetObjects.dispatchCommand({
      categoryRange: {
        start: { row: 1, col: 3 },
        end: { row: 1, col: 3 },
      },
      kind: "setChartDataConfiguration",
      objectId: object!.id,
      series: [
        { sourceIndex: 0 },
        {
          valuesSource: {
            range: { start: { row: 1, col: 4 }, end: { row: 3, col: 4 } },
            sheetId,
          },
        },
      ],
    })).toBe(true);
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object!.id]).toMatchObject({
      categories: [{text: "North"}, {text: "2"}],
      series: [
        {points: [{"y": {"numericValue": 10}}, {"y": {"numericValue": 15}}]},
        {points: [{"y": {"numericValue": 12}}, {"y": {"numericValue": 18}}, {"y": {"numericValue": 25}}]},
      ],
    });
  });

  it("bulk-configures dual-origin Bubble series with duplicate metadata indexes and restores them", () => {
    const sheetId = activeSheetId(session);
    for (const [row, col, input] of [
      [0, 0, "Label"], [0, 1, "X"], [0, 2, "Y"], [0, 3, "Size"],
      [1, 0, "A"], [1, 1, "1"], [1, 2, "10"], [1, 3, "100"],
      [2, 0, "B"], [2, 1, "2"], [2, 2, "20"], [2, 3, "200"],
      [0, 4, "3"], [1, 4, "4"],
      [0, 5, "30"], [1, 5, "40"],
      [0, 6, "300"], [1, 6, "400"],
    ] as const) {
      engine.setCellInput(sheetId, row, col, input);
    }
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 3 });
    const object = session.sheetObjects.createChartFromSelection();
    expect(session.sheetObjects.setChartSourceOrientation(object!.id, "columns"))
      .not.toBeNull();
    expect(session.sheetObjects.setChartType(object!.id, "bubble")).not.toBeNull();
    const before = engine.getSheetObject(object!.id)?.chart?.series;
    const range = (startRow: number, col: number, endRow: number) => ({
      range: { start: { row: startRow, col }, end: { row: endRow, col } },
      sheetId,
    });
    const configured = [{
      bubbleSizeSource: range(1, 3, 2),
      sourceIndex: 1,
      valuesSource: range(1, 2, 2),
      xValuesSource: range(1, 1, 2),
    }, {
      bubbleSizeSource: range(0, 6, 1),
      sourceIndex: 1,
      valuesSource: range(0, 5, 1),
      xValuesSource: range(0, 4, 1),
    }];

    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartDataConfiguration",
      objectId: object!.id,
      series: configured,
    })).toBe(true);
    expect(engine.getSheetObject(object!.id)?.chart?.series).toEqual(configured);
    expect(engine.getResolvedChartData(object!.id)?.series).toMatchObject([
      { sourceIndex: 1, values: [10, 20], xValues: [1, 2] },
      { sourceIndex: 1, values: [30, 40], xValues: [3, 4] },
    ]);

    session.undo();
    expect(engine.getSheetObject(object!.id)?.chart?.series).toEqual(before);
    session.redo();
    expect(engine.getSheetObject(object!.id)?.chart?.series).toEqual(configured);
  });

  it("validates dual-origin Bubble metadata indexes from the full configured source", () => {
    const sheetId = activeSheetId(session);
    for (const [row, col, input] of [
      [0, 0, "Label"], [0, 1, "X"], [0, 2, "Y"], [0, 3, "Size"],
      [1, 0, "A"], [1, 1, "1"], [1, 2, "10"], [1, 3, "100"],
      [2, 0, "B"], [2, 1, "2"], [2, 2, "20"], [2, 3, "200"],
    ] as const) {
      engine.setCellInput(sheetId, row, col, input);
    }
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 3 });
    const object = session.sheetObjects.createChartFromSelection();
    expect(session.sheetObjects.setChartSourceOrientation(object!.id, "columns"))
      .not.toBeNull();
    expect(session.sheetObjects.setChartType(object!.id, "bubble")).not.toBeNull();
    const before = engine.getSheetObject(object!.id)?.chart?.series;
    const roleSources = {
      bubbleSizeSource: {
        range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
        sheetId,
      },
      valuesSource: {
        range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
        sheetId,
      },
      xValuesSource: {
        range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
        sheetId,
      },
    };
    const configured = [
      { ...roleSources, sourceIndex: 0 },
      { ...roleSources, sourceIndex: 2 },
    ];

    expect(engine.getResolvedBubbleChartDefinition(object!.id)?.configuredSourceIndexes)
      .toEqual([0, 1, 2]);
    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartDataConfiguration",
      objectId: object!.id,
      series: configured,
    })).toBe(true);
    expect(engine.getSheetObject(object!.id)?.chart?.series).toEqual(configured);
    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartDataConfiguration",
      objectId: object!.id,
      series: [{ ...roleSources, sourceIndex: 3 }],
    })).toBe(false);
    expect(engine.getSheetObject(object!.id)?.chart?.series).toEqual(configured);

    session.undo();
    expect(engine.getSheetObject(object!.id)?.chart?.series).toEqual(before);
    session.redo();
    expect(engine.getSheetObject(object!.id)?.chart?.series).toEqual(configured);
  });

  it("exposes chart display options in the editor read model", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Jan");
    engine.setCellInput(sheetId, 0, 1, "10");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    const object = session.sheetObjects.createChartFromSelection();

    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      dataLabels: false,
      showCategoryAxis: true,
      showGridlines: true,
      showLegend: true,
      showValueAxis: true,
    });

    expect(session.sheetObjects.dispatchCommand({
      kind: "updateChartSpec",
      objectId: object!.id,
      spec: {
        dataLabels: true,
        showGridlines: false,
        showValueAxis: false,
      },
    })).toBe(true);
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      dataLabels: true,
      showCategoryAxis: true,
      showGridlines: false,
      showValueAxis: false,
    });

  });

  it("exposes durable chart sources and advanced editor options", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Month");
    engine.setCellInput(sheetId, 0, 1, "Revenue");
    engine.setCellInput(sheetId, 1, 0, "Jan");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 0, "Feb");
    engine.setCellInput(sheetId, 2, 1, "15");
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    });
    expect(engine.defineNamedRange("ChartData", {
      sheetId,
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
    })).toBe(true);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });
    const object = session.sheetObjects.createChartFromSelection();

    expect(session.sheetObjects.dispatchCommand({
      kind: "updateChartSource",
      objectId: object!.id,
      source: {
        kind: "table",
        tableId: table!.id,
        columnIds: [table!.columns[0]!.id, table!.columns[1]!.id],
        orientation: "columns",
      },
    })).toBe(true);
    expect(session.sheetObjects.dispatchCommand({
      kind: "updateChartSpec",
      objectId: object!.id,
      spec: {
        axes: {
          primaryValue: { majorUnit: 5, maximum: 20, minimum: 0 },
        },
        dataLabelOptions: {
          position: "outsideEnd",
          showCategoryName: true,
          showValue: true,
        },
        dataOptions: {
          blankCellMode: "connect",
          includeHiddenRows: false,
        },
        legend: { overlay: true, position: "top" },
        series: [{
          axisGroup: "secondary",
          chartType: "line",
          sourceIndex: 0,
          xValuesSource: {
            range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
            sheetId,
          },
        }],
        showTitle: false,
        style: { palette: ["#123456", "#abcdef"] },
      },
    })).toBe(true);

    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      axes: {
        primaryValue: { majorUnit: 5, maximum: 20, minimum: 0 },
      },
      dataLabelOptions: {
        position: "outsideEnd",
        showCategoryName: true,
        showValue: true,
      },
      dataOptions: {
        blankCellMode: "connect",
        includeHiddenRows: false,
      },
      legend: { overlay: true, position: "top" },
      namedRangeSourceOptions: [{
        name: "ChartData",
        sheetId,
        sheetName: "Sheet1",
      }],
      series: [{
        axisGroup: "secondary",
        chartTypeOverride: "line",
        xValuesRangeText: "A2:A3",
        xValuesSheetId: sheetId,
      }],
      showTitle: false,
      sourceKind: "table",
      sourceTableColumnIds: [table!.columns[0]!.id, table!.columns[1]!.id],
      sourceTableId: table!.id,
      style: { palette: ["#123456", "#abcdef"] },
      tableSourceOptions: [{
        id: table!.id,
        name: table!.name,
        sheetId,
        sheetName: "Sheet1",
      }],
    });

    expect(session.sheetObjects.dispatchCommand({
      kind: "updateChartSource",
      objectId: object!.id,
      source: {
        kind: "namedRange",
        name: "ChartData",
        orientation: "rows",
      },
    })).toBe(true);
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      sourceKind: "namedRange",
      sourceNamedRangeName: "ChartData",
      sourceOrientation: "rows",
    });
  });

  it("formats chart labels with the source cells' display format", () => {
    const { engine: localEngine, session: localSession } = createHarness("en-US");
    const sheetId = activeSheetId(localSession);
    localEngine.setCellInput(sheetId, 0, 0, "Month");
    localEngine.setCellInput(sheetId, 0, 1, "Sales");
    localEngine.setCellInput(sheetId, 1, 0, "Jan");
    localEngine.setCellInput(sheetId, 1, 1, "1200");
    localEngine.setCellInput(sheetId, 2, 0, "Feb");
    localEngine.setCellInput(sheetId, 2, 1, "2400");
    localSession.selection.setRange({ row: 1, col: 1 }, { row: 2, col: 1 });
    localSession.toolbar.formatSelectedCells({ displayFormat: "#,##0.00" });
    localSession.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });
    const object = localSession.sheetObjects.createChartFromSelection();

    const displayFormat = localSession.sheetObjects
      .getChartValueDisplayFormat(object!.id);
    expect(displayFormat).toBe("#,##0.00");
    expect(localSession.sheetObjects.formatChartValue(1200, displayFormat!))
      .toBe("1,200.00");
  });

  it("records chart editor commands in session history", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Month");
    engine.setCellInput(sheetId, 0, 1, "Revenue");
    engine.setCellInput(sheetId, 1, 0, "Jan");
    engine.setCellInput(sheetId, 1, 1, "10");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    const object = session.sheetObjects.createChartFromSelection();

    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartTitle",
      objectId: object!.id,
      title: "Revenue Trend",
    })).toBe(true);
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      title: "Revenue Trend",
    });

    session.undo();
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      title: "Chart 1",
    });

    session.redo();
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      title: "Revenue Trend",
    });

    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartSourceOrientation",
      objectId: object!.id,
      orientation: "rows",
    })).toBe(true);
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      sourceOrientation: "rows",
    });

    session.undo();
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      sourceOrientation: "columns",
    });

    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartType",
      objectId: object!.id,
      chartType: "line",
    })).toBe(true);
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      chartType: "line",
    });

    session.undo();
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      chartType: "column",
    });

    expect(session.sheetObjects.dispatchCommand({
      kind: "setChartSeriesColor",
      objectId: object!.id,
      seriesIndex: 0,
      color: "#123456",
    })).toBe(true);
    expect(session.sheetObjects.getChartEditorReadModel()?.series[0]).toMatchObject({
      color: "#123456",
    });

    session.undo();
    expect(session.sheetObjects.getChartEditorReadModel()?.series[0]).toMatchObject({
      color: "#4285f4",
    });
  });

  it("starts editing from typed text and commits to the active cell", () => {
    session.editor.insertText("5");
    session.editor.insertText("0");

    expect(session.getState()).toMatchObject({
      editingCell: { row: 0, col: 0 },
      editValue: "50",
      editorSelectionStart: 2,
      editorSelectionEnd: 2,
    });

    session.editor.commitEdit();

    expect(cellValue(engine, session, 0, 0)).toBe(50);
  });

  it("dispatches editor command descriptors through the editor facet", () => {
    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.editor.dispatch({
      kind: "startEditing",
      initialValue: "draft",
    })).toEqual({ handled: true });
    expect(session.getState()).toMatchObject({
      editingCell: { row: 0, col: 0 },
      editValue: "draft",
      editorSelectionStart: 5,
      editorSelectionEnd: 5,
      clipboardOverlayVisible: false,
    });

    expect(session.editor.dispatch({
      kind: "updateEditValue",
      value: "draft text",
      selectionStart: 5,
      selectionEnd: 10,
    })).toEqual({ handled: true });
    expect(session.getState()).toMatchObject({
      editValue: "draft text",
      editorSelectionStart: 5,
      editorSelectionEnd: 10,
      formulaAutocompleteIndex: 0,
    });

    expect(session.editor.dispatch({
      kind: "setEditorSelection",
      start: 5,
      end: 10,
    })).toEqual({ handled: false });

    expect(session.editor.dispatch({
      kind: "setFormulaSignatureOptionIndex",
      index: 3,
    })).toEqual({ handled: true });
    expect(session.getState()).toMatchObject({
      formulaAutocompleteIndex: -1,
      formulaSignatureOptionIndex: 3,
    });

    expect(session.editor.dispatch({ kind: "commitEdit" })).toEqual({
      handled: true,
    });
    expect(cellValue(engine, session, 0, 0)).toBe("draft text");
    expect(session.editor.dispatch({ kind: "commitEdit" })).toEqual({
      handled: false,
    });
    expect(session.editor.dispatch({
      kind: "applyFormulaAutocomplete",
      index: "0",
    })).toEqual({ handled: false });
  });

  it("keeps editor command state changes on the editor facet", () => {
    expect(session.editor.dispatch({
      kind: "startEditing",
      initialValue: "=SU",
    })).toEqual({ handled: true });

    expect(session.editor.getFormulaAssistState()).toEqual({
      autocompleteIndex: -1,
      signatureOptionIndex: -1,
    });

    session.editor.setEditorSelection(3, 3);
    session.editor.setFormulaAutocompleteIndex(0);

    expect(session.editor.getFormulaAssistModel().autocomplete.result?.suggestions[0])
      .toMatchObject({ label: "SUM" });
  });

  it("exposes display settings from the backing engine", () => {
    const engine = new SpreadsheetEngine({
      persistence: null,
      rows: 20,
      cols: 10,
      locale: "fr-FR",
      functionLanguage: "fr",
      dateOrderPreference: "dmy",
      decimalSeparator: ",",
      thousandsSeparator: " ",
    });
    const session = new SpreadsheetSession(engine);

    expect(session.grid.getDisplaySettings()).toEqual({
      dateOrderPreference: "dmy",
      decimalSeparator: ",",
      functionLanguage: "fr",
      locale: "fr-FR",
      thousandsSeparator: " ",
    });
  });

  it("exposes grid size from the backing engine", () => {
    const { session } = createHarness();

    expect(session.grid.getGridSize()).toEqual({
      cols: 10,
      rows: 20,
    });
  });

  it("derives toolbar action state from session and workbook state", () => {
    session.toolbar.executeSettingsCommand({
      kind: "setToolbarSettings",
      settings: {
        currencySymbol: "€",
        dateOrderPreference: "dmy",
        decimalSeparator: ",",
        functionLanguage: "fr",
        locale: "fr-FR",
        thousandsSeparator: " ",
      },
    });

    session.selection.setActiveCell({ row: 3, col: 2 });
    expect(session.toolbar.freezePanesAtActiveCell()).toBe(true);

    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "North");
    engine.setCellInput(sheetId, 1, 1, "42");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    const table = session.tables.createFromSelection({ name: "SalesData" });

    const model = session.toolbar.getActionsModel();

    expect(model.freeze).toMatchObject({
      enabled: true,
      frozenColumns: 2,
      frozenRows: 3,
      hasFrozenPanes: true,
    });
    expect(model.settings.settings).toEqual({
      currencySymbol: "€",
      dateOrderPreference: "dmy",
      decimalSeparator: ",",
      functionLanguage: "fr",
      locale: "fr-FR",
      thousandsSeparator: " ",
    });
    expect(model.table.activeTable?.id).toBe(table?.id);
    expect(model.isEditing).toBe(false);

    session.editor.startEditing();

    expect(session.toolbar.getActionsModel()).toMatchObject({
      isEditing: true,
      table: {
        activeTable: null,
      },
    });
  });

  it("dispatches toolbar settings command descriptors", () => {
    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.toolbar.dispatchSettingsCommand({
      kind: "setToolbarSettings",
      settings: {
        currencySymbol: "€",
        dateOrderPreference: "dmy",
        decimalSeparator: ",",
        functionLanguage: "fr",
        locale: "fr-FR",
        thousandsSeparator: " ",
      },
    })).toBe(true);

    expect(session.toolbar.getActionsModel().settings.settings).toEqual({
      currencySymbol: "€",
      dateOrderPreference: "dmy",
      decimalSeparator: ",",
      functionLanguage: "fr",
      locale: "fr-FR",
      thousandsSeparator: " ",
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);
    expect(session.toolbar.dispatchSettingsCommand({
      kind: "setToolbarSettings",
      settings: { functionLanguage: "es" },
    })).toBe(false);
    expect(session.toolbar.dispatchSettingsCommand({
      kind: "setToolbarSettings",
      settings: {},
    })).toBe(false);
  });

  it("exposes toolbar read models and command dispatch through the toolbar facet", () => {
    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.toolbar.getActionsModel().settings.settings).toEqual(
      session.toolbar.getActionsModel().settings.settings,
    );
    expect(session.toolbar.dispatchSettingsCommand({
      kind: "setToolbarSettings",
      settings: { currencySymbol: "€" },
    })).toBe(true);
    expect(session.toolbar.getSettings().currencySymbol).toBe("€");
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.toolbar.dispatchFormattingCommand({
      kind: "toggleTextStyle",
      style: "bold",
    })).toBe(true);
    expect(session.toolbar.getFormattingModel().formatting.activeCellFormat?.bold).toBe(true);
    expect(session.toolbar.dispatch({ kind: "notToolbar" })).toBe(false);
  });

  it("derives and dispatches toolbar freeze-pane command descriptors", () => {
    let freeze = session.toolbar.getActionsModel().freeze;

    expect(freeze).toMatchObject({
      enabled: true,
      frozenColumns: 0,
      frozenRows: 0,
      hasFrozenPanes: false,
    });
    expect(freeze.options).toEqual([
      {
        active: false,
        command: { kind: "freezePanesAtActiveCell" },
        enabled: true,
        id: "freeze-panes",
      },
      {
        active: false,
        command: { kind: "freezeTopRow" },
        enabled: true,
        id: "freeze-top-row",
      },
      {
        active: false,
        command: { kind: "freezeFirstColumn" },
        enabled: true,
        id: "freeze-first-column",
      },
      {
        active: false,
        command: { kind: "unfreezePanes" },
        enabled: false,
        id: "unfreeze",
      },
    ]);

    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    const freezeTopRowCommand = freeze.options.find((option) => option.id === "freeze-top-row")?.command;
    expect(freezeTopRowCommand).toEqual({ kind: "freezeTopRow" });
    expect(session.toolbar.dispatchFreezePaneCommand(freezeTopRowCommand)).toBe(true);
    expect(engine.getState().sheets[activeSheetId(session)]).toMatchObject({
      frozenColumns: 0,
      frozenRows: 1,
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    freeze = session.toolbar.getActionsModel().freeze;
    expect(freeze).toMatchObject({
      frozenColumns: 0,
      frozenRows: 1,
      hasFrozenPanes: true,
    });
    expect(freeze.options.find((option) => option.id === "freeze-top-row")).toMatchObject({
      active: true,
      enabled: true,
    });
    expect(freeze.options.find((option) => option.id === "unfreeze")).toMatchObject({
      active: false,
      enabled: true,
      command: { kind: "unfreezePanes" },
    });

    expect(session.toolbar.dispatchFreezePaneCommand({ kind: "notToolbarFreeze" })).toBe(false);

    session.editor.startEditing();
    freeze = session.toolbar.getActionsModel().freeze;
    expect(freeze.enabled).toBe(false);
    expect(freeze.options.every((option) => !option.enabled)).toBe(true);
    expect(session.toolbar.dispatchFreezePaneCommand({ kind: "unfreezePanes" })).toBe(false);
    expect(engine.getState().sheets[activeSheetId(session)]).toMatchObject({
      frozenColumns: 0,
      frozenRows: 1,
    });
  });

  it("toggles worksheet gridlines through a serializable one-step history command", () => {
    const sheetId = activeSheetId(session);
    expect(engine.setWorksheetPrintSettings(sheetId, { printGridlines: true })).toBe(true);
    let gridlines = session.toolbar.getActionsModel().gridlines;

    expect(gridlines).toEqual({
      checked: true,
      command: { kind: "setWorksheetGridlines", showGridlines: false },
      enabled: true,
    });
    expect(JSON.parse(JSON.stringify(gridlines.command))).toEqual(gridlines.command);
    expect(session.toolbar.dispatchGridlinesCommand(gridlines.command)).toBe(true);
    expect(engine.getState().sheets[sheetId]?.showGridlines).toBe(false);
    expect(engine.getWorksheetPrintSettings(sheetId)!.printGridlines).toBe(true);

    gridlines = session.toolbar.getActionsModel().gridlines;
    expect(gridlines).toEqual({
      checked: false,
      command: { kind: "setWorksheetGridlines", showGridlines: true },
      enabled: true,
    });

    session.undo();
    expect(engine.getState().sheets[sheetId]?.showGridlines).toBe(true);
    session.redo();
    expect(engine.getState().sheets[sheetId]?.showGridlines).toBe(false);

    expect(session.toolbar.dispatchGridlinesCommand({
      kind: "setWorksheetGridlines",
      showGridlines: "yes",
    })).toBe(false);

    session.editor.startEditing();
    gridlines = session.toolbar.getActionsModel().gridlines;
    expect(gridlines.enabled).toBe(false);
    expect(session.toolbar.dispatchGridlinesCommand(gridlines.command)).toBe(false);
    expect(engine.getState().sheets[sheetId]?.showGridlines).toBe(false);
  });

  it("derives and dispatches toolbar clear command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "42");
    session.toolbar.formatSelectedCells({ bold: true });

    const clear = session.toolbar.getActionsModel().clear;

    expect(clear).toEqual({
      enabled: true,
      options: [
        {
          command: { kind: "clearContent" },
          enabled: true,
          id: "content",
        },
        {
          command: { kind: "clearFormatting" },
          enabled: true,
          id: "formatting",
        },
        {
          command: { kind: "clearAll" },
          enabled: true,
          id: "all",
        },
      ],
      primary: {
        command: { kind: "clearFormatting" },
        enabled: true,
        id: "formatting",
      },
    });

    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    expect(session.toolbar.dispatchClearCommand(clear.options[0].command)).toBe(true);
    expect(cellValue(engine, session, 0, 0)).toBeNull();
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.toolbar.dispatchClearCommand({ kind: "notClear" })).toBe(false);

    session.editor.startEditing();
    const editingClear = session.toolbar.getActionsModel().clear;
    expect(editingClear.enabled).toBe(false);
    expect(editingClear.options.every((option) => !option.enabled)).toBe(true);
    expect(session.toolbar.dispatchClearCommand({ kind: "clearAll" })).toBe(false);
  });

  it("propagates validation results through clear commands atomically", () => {
    const sheetId = activeSheetId(session);
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["North"],
      allowBlank: false,
    });
    engine.setCellInput(sheetId, 0, 0, "North");
    session.toolbar.formatSelectedCells({ bold: true });
    const undoDepth = session.getState().undoStack.length;

    const dispatched = session.toolbar.dispatchClearCommand({ kind: "clearContent" });
    expect(dispatched).toMatchObject({
      handled: false,
      writeResult: { ok: false },
    });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("North");
    expect(session.getState().undoStack).toHaveLength(undoDepth);
    expect(session.getState().dataValidationFeedback).toMatchObject({
      kind: "error",
      message: expect.any(String),
      coord: { row: 0, col: 0 },
    });

    const clearAll = session.toolbar.clearSelectedAll();
    expect(clearAll).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(engine.getState().sheets[sheetId].dataValidationRules).toBeUndefined();
    expect(session.getState().undoStack).toHaveLength(undoDepth + 1);

    session.selection.setActiveCell({ row: 0, col: 1 });
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
      values: ["North"],
      allowBlank: false,
      invalidBehavior: "warn",
    });
    engine.setCellInput(sheetId, 0, 1, "North");

    const clearWarning = session.toolbar.clearSelection();
    expect(clearWarning).toMatchObject({
      ok: true,
      warnings: [{ code: "dataValidationWarning", coord: { row: 0, col: 1 } }],
    });
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("");
    expect(session.getState().dataValidationFeedback).toMatchObject({
      kind: "warning",
      coord: { row: 0, col: 1 },
    });
  });

  it("derives and dispatches toolbar range-filter command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "North");
    engine.setCellInput(sheetId, 1, 1, "42");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });

    let filter = session.toolbar.getActionsModel().filter;
    expect(filter).toEqual({
      canClearFilters: false,
      canCreateFilter: true,
      primary: {
        active: false,
        command: { kind: "createRangeFilterFromSelection" },
        enabled: true,
        state: "createFilter",
      },
    });

    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    expect(session.filters.dispatchToolbarCommand(filter.primary.command)).toBe(true);
    expect(session.filters.canClearRangeFilters()).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    filter = session.toolbar.getActionsModel().filter;
    expect(filter.primary).toEqual({
      active: true,
      command: { kind: "clearRangeFilters" },
      enabled: true,
      state: "clearFilter",
    });
    expect(session.filters.dispatchToolbarCommand(filter.primary.command)).toBe(true);
    expect(session.filters.canClearRangeFilters()).toBe(false);

    expect(session.filters.dispatchToolbarCommand({ kind: "notFilter" })).toBe(false);

    session.editor.startEditing();
    filter = session.toolbar.getActionsModel().filter;
    expect(filter.primary).toMatchObject({
      enabled: false,
      state: "editingUnavailable",
    });
    expect(session.filters.dispatchToolbarCommand({
      kind: "createRangeFilterFromSelection",
    })).toBe(false);
  });

  it("dispatches create-table command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "North");
    engine.setCellInput(sheetId, 1, 1, "42");
    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    const result = session.tables.dispatchCreateCommand({
      kind: "createTableFromReference",
      reference: "A1:B2",
      hasHeaders: true,
    });
    expect(result.ok).toBe(true);
    expect(result.ok ? result.table.hasHeaders : false).toBe(true);
    expect(Object.values(engine.getState().tables)).toHaveLength(1);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.tables.dispatchCreateCommand({
      kind: "createTableFromReference",
      reference: "",
      hasHeaders: true,
    })).toEqual({ ok: false, code: "empty" });
    expect(session.tables.dispatchCreateCommand({
      kind: "createTableFromReference",
      reference: "A1:B2",
      hasHeaders: "yes",
    })).toEqual({ ok: false, code: "invalidReference" });
  });

  it("dispatches table-structure command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "North");
    engine.setCellInput(sheetId, 1, 1, "42");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    const createdTable = session.tables.createFromSelection({ name: "SalesData" });
    expect(createdTable).not.toBeNull();

    session.clipboard.copy();
    expect(session.tables.dispatchStructureCommand({
      kind: "resizeTable",
      tableId: createdTable!.id,
      bounds: {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 1 },
      },
    })?.range).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.tables.setTotalRow(createdTable!.id, true)).not.toBeNull();
    session.clipboard.copy();
    expect(session.tables.dispatchStructureCommand({
      kind: "setTableColumnTotal",
      tableId: createdTable!.id,
      columnIdOrIndex: 1,
      totalFunction: "sum",
    })).not.toBeNull();
    expect(engine.getCellData(sheetId, 3, 1)?.input).toBe("=SUBTOTAL(109,[Amount])");
    expect(session.getState().clipboardOverlayVisible).toBe(false);
  });

  it("derives and dispatches toolbar table style command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "North");
    engine.setCellInput(sheetId, 1, 1, "42");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    const createdTable = session.tables.createFromSelection({ name: "SalesData" });

    let tableModel = session.toolbar.getActionsModel().table;
    expect(tableModel.activeTable?.id).toBe(createdTable?.id);
    expect(tableModel.convertToRangeCommand).toEqual({
      kind: "removeTable",
      tableId: createdTable?.id,
    });
    const convertToRangeCommand = tableModel.convertToRangeCommand;
    expect(tableModel.styleOptions?.options).toEqual([
      {
        checked: true,
        command: {
          kind: "setTableStyleOption",
          option: "showHeaderRow",
          tableId: createdTable?.id,
          value: false,
        },
        enabled: true,
        id: "headerRow",
      },
      {
        checked: false,
        command: {
          kind: "setTableTotalRow",
          tableId: createdTable?.id,
          value: true,
        },
        enabled: true,
        id: "totalRow",
      },
      {
        checked: true,
        command: {
          kind: "setTableStyleOption",
          option: "bandedRows",
          tableId: createdTable?.id,
          value: false,
        },
        enabled: true,
        id: "bandedRows",
      },
      {
        checked: false,
        command: {
          kind: "setTableStyleOption",
          option: "bandedColumns",
          tableId: createdTable?.id,
          value: true,
        },
        enabled: true,
        id: "bandedColumns",
      },
      {
        checked: false,
        command: {
          kind: "setTableStyleOption",
          option: "firstColumn",
          tableId: createdTable?.id,
          value: true,
        },
        enabled: true,
        id: "firstColumn",
      },
      {
        checked: false,
        command: {
          kind: "setTableStyleOption",
          option: "lastColumn",
          tableId: createdTable?.id,
          value: true,
        },
        enabled: true,
        id: "lastColumn",
      },
      {
        checked: true,
        command: {
          kind: "setTableStyleOption",
          option: "showFilterButtons",
          tableId: createdTable?.id,
          value: false,
        },
        enabled: true,
        id: "filterButton",
      },
    ]);

    const bandedColumns = tableModel.styleOptions?.options.find((option) => option.id === "bandedColumns");
    const totalRow = tableModel.styleOptions?.options.find((option) => option.id === "totalRow");
    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    expect(session.tables.dispatchToolbarCommand(bandedColumns?.command)).toBe(true);
    expect(session.tables.dispatchToolbarCommand(totalRow?.command)).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    tableModel = session.toolbar.getActionsModel().table;
    expect(tableModel.activeTable?.showTotals).toBe(true);
    expect(tableModel.styleOptions?.options.find((option) => option.id === "bandedColumns")).toMatchObject({
      checked: true,
      command: {
        kind: "setTableStyleOption",
        option: "bandedColumns",
        tableId: createdTable?.id,
        value: false,
      },
    });

    const headerRow = tableModel.styleOptions?.options.find((option) => option.id === "headerRow");
    expect(session.tables.dispatchToolbarCommand(headerRow?.command)).toBe(true);
    expect(engine.getState().tables[createdTable!.id]?.style?.showHeaderRow).toBe(false);

    expect(session.tables.dispatchToolbarCommand({
      kind: "setTableStyleOption",
      option: "unknown",
      tableId: createdTable?.id ?? "",
      value: true,
    })).toBe(false);

    expect(session.tables.dispatchToolbarCommand(convertToRangeCommand)).toBe(true);
    expect(engine.getState().tables[createdTable!.id]).toBeUndefined();
  });

  it("dispatches toolbar table dialog command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Price");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 1, 2, "5");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "3");
    engine.setCellInput(sheetId, 2, 2, "7");
    engine.setCellInput(sheetId, 3, 0, "Tea");
    engine.setCellInput(sheetId, 3, 1, "2");
    engine.setCellInput(sheetId, 3, 2, "9");
    engine.setCellInput(sheetId, 4, 0, "Mint");
    engine.setCellInput(sheetId, 4, 1, "4");
    engine.setCellInput(sheetId, 4, 2, "11");
    session.selection.setRange({ row: 0, col: 0 }, { row: 4, col: 2 });
    const createdTable = session.tables.createFromSelection({ name: "SalesData" });
    expect(createdTable).toBeTruthy();

    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    expect(session.tables.dispatchToolbarCommand({
      kind: "renameTable",
      tableId: createdTable!.id,
      name: "SalesByProduct",
    })).toBe(true);
    expect(engine.getState().tables[createdTable!.id]?.name).toBe("SalesByProduct");
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.tables.dispatchToolbarCommand({
      kind: "renameTable",
      tableId: createdTable!.id,
      name: "A1",
    })).toBe(false);
    expect(engine.getState().tables[createdTable!.id]?.name).toBe("SalesByProduct");

    expect(session.tables.dispatchToolbarCommand({
      kind: "removeTableDuplicates",
      tableId: createdTable!.id,
      columnIndexes: [0, 1],
    })).toBe(true);
    expect(engine.getState().tables[createdTable!.id]?.range.end.row).toBe(3);
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Mint");

    expect(session.tables.dispatchToolbarCommand({
      kind: "sortTableByColumns",
      tableId: createdTable!.id,
      sortKeys: [{ columnIndex: 0, order: "asc" }],
    })).toBe(true);
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Coffee");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Mint");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("Tea");

    expect(session.tables.dispatchToolbarCommand({
      kind: "removeTableDuplicates",
      tableId: createdTable!.id,
      columnIndexes: [-1],
    })).toBe(false);
    expect(session.tables.dispatchToolbarCommand({
      kind: "sortTableByColumns",
      tableId: createdTable!.id,
      sortKeys: [{ columnIndex: -1, order: "asc" }],
    })).toBe(false);
  });

  it("derives and dispatches toolbar merge command descriptors", () => {
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    let merge = session.toolbar.getActionsModel().merge;

    expect(merge.primary).toEqual({
      active: false,
      command: { kind: "mergeSelection", mode: "all" },
      enabled: true,
      state: "selectedCells",
    });
    expect(merge.menu).toEqual({
      enabled: true,
      state: "available",
    });
    expect(merge.options).toEqual([
      {
        command: { kind: "mergeSelection", mode: "all" },
        enabled: true,
        mode: "all",
      },
      {
        command: { kind: "mergeSelection", mode: "horizontal" },
        enabled: true,
        mode: "horizontal",
      },
      {
        command: { kind: "mergeSelection", mode: "vertical" },
        enabled: true,
        mode: "vertical",
      },
    ]);

    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    expect(session.toolbar.dispatchMergeCommand(merge.primary.command)).toBe(true);
    expect(session.toolbar.hasMergeInSelection()).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    merge = session.toolbar.getActionsModel().merge;
    expect(merge.primary).toEqual({
      active: true,
      command: { kind: "splitSelection" },
      enabled: true,
      state: "splitSelection",
    });
    expect(session.toolbar.dispatchMergeCommand(merge.primary.command)).toBe(true);
    expect(session.toolbar.hasMergeInSelection()).toBe(false);

    expect(session.toolbar.dispatchMergeCommand({ kind: "mergeSelection", mode: "diagonal" })).toBe(false);

    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    session.editor.startEditing();
    merge = session.toolbar.getActionsModel().merge;
    expect(merge.primary).toMatchObject({
      enabled: false,
      state: "editingUnavailable",
    });
    expect(merge.menu).toEqual({
      enabled: false,
      state: "editingUnavailable",
    });
    expect(merge.options.every((option) => !option.enabled)).toBe(true);
    expect(session.toolbar.dispatchMergeCommand({ kind: "mergeSelection", mode: "all" })).toBe(false);
    expect(session.toolbar.hasMergeInSelection()).toBe(false);
  });

  it("derives toolbar formatting state from session and workbook state", () => {
    session.toolbar.executeSettingsCommand({
      kind: "setToolbarSettings",
      settings: {
        currencySymbol: "€",
        dateOrderPreference: "dmy",
        decimalSeparator: ",",
        functionLanguage: "fr",
        locale: "fr-FR",
        thousandsSeparator: " ",
      },
    });
    session.toolbar.executeCustomColorCommand({
      kind: "rememberCustomColor",
      color: "#ABCDEF",
    });

    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "42");
    session.toolbar.formatSelectedCells({
      displayFormat: "#,##0.00",
      fontFamily: "Georgia, serif",
      fontSize: 18,
      textColor: "#123456",
      wrapStyle: "wrap",
    });
    session.toolbar.setNextBorderColor("#445566");
    session.toolbar.setNextBorderWidth(3);
    session.toolbar.setNextBorderLineStyle("dashed");
    session.toolbar.applyBorderPreset("outer");

    const model = session.toolbar.getFormattingModel();

    expect(model.border).toEqual({
      hasSelectionBorders: true,
      nextBorderColor: "#445566",
      nextBorderLineStyle: "dashed",
      nextBorderWidth: 3,
    });
    expect(model.formatting).toMatchObject({
      activeCellLabel: "A1",
      currencySymbol: "€",
      customColors: ["#abcdef"],
      currentDisplayFormat: "#,##0.00",
      currentFontFamily: "Georgia, serif",
      currentFontSize: 18,
      currentWrapStyle: "wrap",
      dateOrderPreference: "dmy",
      decimalSeparator: ",",
      functionLanguage: "fr",
      locale: "fr-FR",
      resolvedCurrencySymbol: "€",
      thousandsSeparator: " ",
    });
    expect(model.formatting.displayFormatShortcuts).toEqual([
      {
        active: false,
        command: {
          kind: "setDisplayFormat",
          displayFormat: getCurrencyDisplayFormatValue("€"),
        },
        enabled: true,
        id: "currency",
      },
      {
        active: false,
        command: {
          kind: "setDisplayFormat",
          displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
        },
        enabled: true,
        id: "percent",
      },
      {
        active: false,
        command: {
          kind: "stepDisplayFormatDecimalPlaces",
          delta: -1,
        },
        enabled: true,
        id: "decreaseDecimalPlaces",
      },
      {
        active: false,
        command: {
          kind: "stepDisplayFormatDecimalPlaces",
          delta: 1,
        },
        enabled: true,
        id: "increaseDecimalPlaces",
      },
    ]);
    expect(model.formatting.textStyles).toEqual([
      {
        active: false,
        command: { kind: "toggleTextStyle", style: "bold" },
        enabled: true,
        style: "bold",
      },
      {
        active: false,
        command: { kind: "toggleTextStyle", style: "italic" },
        enabled: true,
        style: "italic",
      },
      {
        active: false,
        command: { kind: "toggleTextStyle", style: "underline" },
        enabled: true,
        style: "underline",
      },
      {
        active: false,
        command: { kind: "toggleTextStyle", style: "strikethrough" },
        enabled: true,
        style: "strikethrough",
      },
    ]);
    expect(model.formatting.activeCellData?.format).toMatchObject({
      displayFormat: "#,##0.00",
      fontFamily: "Georgia, serif",
      fontSize: 18,
      textColor: "#123456",
      wrapStyle: "wrap",
    });
  });

  it("dispatches custom color command descriptors", () => {
    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.toolbar.dispatchCustomColorCommand({
      kind: "rememberCustomColor",
      color: "#ABCDEF",
    })).toBe(true);

    expect(session.toolbar.getFormattingModel().formatting.customColors).toEqual([
      "#abcdef",
    ]);
    expect(session.getState().clipboardOverlayVisible).toBe(false);
    expect(session.toolbar.dispatchCustomColorCommand({
      kind: "rememberCustomColor",
      color: 123,
    })).toBe(false);
  });

  it("dispatches toolbar text-style command descriptors", () => {
    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    const bold = session.toolbar.getFormattingModel()
      .formatting
      .textStyles
      .find((option) => option.style === "bold");
    expect(bold).toMatchObject({
      active: false,
      command: { kind: "toggleTextStyle", style: "bold" },
      enabled: true,
    });

    expect(session.toolbar.dispatchFormattingCommand(bold?.command)).toBe(true);
    expect(session.toolbar.getFormattingModel().formatting.textStyles[0]).toMatchObject({
      active: true,
      style: "bold",
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.toolbar.dispatchFormattingCommand({ kind: "toggleTextStyle", style: "outline" })).toBe(false);
  });

  it("derives and dispatches toolbar display-format shortcut descriptors", () => {
    session.toolbar.executeSettingsCommand({
      kind: "setToolbarSettings",
      settings: {
        currencySymbol: "€",
        locale: "fr-FR",
      },
    });
    session.clipboard.copy();

    let formatting = session.toolbar.getFormattingModel().formatting;
    const currency = formatting.displayFormatShortcuts.find((option) => option.id === "currency");
    const percent = formatting.displayFormatShortcuts.find((option) => option.id === "percent");
    const increaseDecimalPlaces = formatting.displayFormatShortcuts
      .find((option) => option.id === "increaseDecimalPlaces");

    expect(currency).toMatchObject({
      active: false,
      command: {
        kind: "setDisplayFormat",
        displayFormat: getCurrencyDisplayFormatValue("€"),
      },
      enabled: true,
    });
    expect(percent).toMatchObject({
      active: false,
      command: {
        kind: "setDisplayFormat",
        displayFormat: DISPLAY_FORMAT_PERCENT_VALUE,
      },
      enabled: true,
    });

    expect(session.toolbar.dispatchFormattingCommand(currency?.command)).toBe(true);
    formatting = session.toolbar.getFormattingModel().formatting;
    expect(formatting.currentDisplayFormat).toBe(getCurrencyDisplayFormatValue("€"));
    expect(formatting.displayFormatShortcuts.find((option) => option.id === "currency")?.active).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.toolbar.dispatchFormattingCommand(percent?.command)).toBe(true);
    formatting = session.toolbar.getFormattingModel().formatting;
    expect(formatting.currentDisplayFormat).toBe(DISPLAY_FORMAT_PERCENT_VALUE);
    expect(formatting.displayFormatShortcuts.find((option) => option.id === "percent")?.active).toBe(true);

    expect(session.toolbar.dispatchFormattingCommand(increaseDecimalPlaces?.command)).toBe(true);
    expect(session.toolbar.getFormattingModel().formatting.currentDisplayFormat).toBe("0.000%");

    expect(session.toolbar.dispatchFormattingCommand({ kind: "stepDisplayFormatDecimalPlaces", delta: 0 })).toBe(false);
    expect(session.toolbar.dispatchFormattingCommand({ kind: "setDisplayFormat", displayFormat: 12 })).toBe(false);
  });

  it("dispatches typed toolbar format value command descriptors", () => {
    expect(session.toolbar.dispatchFormattingCommand({
      kind: "setTextColor",
      color: "#123456",
    })).toBe(true);
    expect(session.toolbar.dispatchFormattingCommand({
      kind: "setBackgroundColor",
      color: "#abcdef",
    })).toBe(true);
    expect(session.toolbar.dispatchFormattingCommand({
      kind: "setFontFamily",
      fontFamily: "Georgia, serif",
    })).toBe(true);
    expect(session.toolbar.dispatchFormattingCommand({
      kind: "setFontSize",
      fontSize: 18,
    })).toBe(true);

    expect(session.toolbar.getFormattingModel().formatting.activeCellFormat).toMatchObject({
      bgColor: "#abcdef",
      fontFamily: "Georgia, serif",
      fontSize: 18,
      textColor: "#123456",
    });

    expect(session.toolbar.dispatchFormattingCommand({
      kind: "setFontSize",
      fontSize: undefined,
    })).toBe(true);
    expect(session.toolbar.getFormattingModel().formatting.activeCellFormat?.fontSize)
      .toBeUndefined();

    expect(session.toolbar.dispatchFormattingCommand({ kind: "setFontSize", fontSize: "18" })).toBe(false);
    expect(session.toolbar.dispatchFormattingCommand({ kind: "setTextColor", color: 123 })).toBe(false);
  });

  it("dispatches toolbar border command descriptors", () => {
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.toolbar.dispatchBorderCommand({
      kind: "setNextBorderColor",
      color: "#123456",
    })).toBe(true);
    expect(session.toolbar.dispatchBorderCommand({
      kind: "setNextBorderWidth",
      width: 2,
    })).toBe(true);
    expect(session.toolbar.dispatchBorderCommand({
      kind: "setNextBorderLineStyle",
      lineStyle: "dashed",
    })).toBe(true);

    expect(session.toolbar.getFormattingModel().border).toMatchObject({
      nextBorderColor: "#123456",
      nextBorderLineStyle: "dashed",
      nextBorderWidth: 2,
    });
    expect(session.toolbar.dispatchBorderCommand({
      kind: "applyBorderPreset",
      preset: "outer",
    })).toBe(true);
    expect(session.toolbar.hasBorderInSelection()).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.toolbar.dispatchBorderCommand({
      kind: "setNextBorderLineStyle",
      lineStyle: "wavy",
    })).toBe(false);
    expect(session.toolbar.dispatchBorderCommand({
      kind: "setNextBorderWidth",
      width: Number.NaN,
    })).toBe(false);
    expect(session.toolbar.dispatchBorderCommand({
      kind: "applyBorderPreset",
      preset: "diagonal",
    })).toBe(false);
  });

  it("derives and dispatches toolbar alignment and wrapping command descriptors", () => {
    let formatting = session.toolbar.getFormattingModel().formatting;

    expect(formatting.horizontalAligns).toEqual([
      {
        active: false,
        align: "left",
        command: { kind: "setHorizontalAlign", align: "left" },
        enabled: true,
      },
      {
        active: false,
        align: "center",
        command: { kind: "setHorizontalAlign", align: "center" },
        enabled: true,
      },
      {
        active: false,
        align: "right",
        command: { kind: "setHorizontalAlign", align: "right" },
        enabled: true,
      },
    ]);
    expect(formatting.verticalAligns).toEqual([
      {
        active: false,
        command: { kind: "setVerticalAlign", verticalAlign: "top" },
        enabled: true,
        verticalAlign: "top",
      },
      {
        active: false,
        command: { kind: "setVerticalAlign", verticalAlign: "middle" },
        enabled: true,
        verticalAlign: "middle",
      },
      {
        active: false,
        command: { kind: "setVerticalAlign", verticalAlign: "bottom" },
        enabled: true,
        verticalAlign: "bottom",
      },
    ]);
    expect(formatting.wrapStyles).toEqual([
      {
        active: true,
        command: { kind: "setWrapStyle", wrapStyle: "overflow" },
        enabled: true,
        wrapStyle: "overflow",
      },
      {
        active: false,
        command: { kind: "setWrapStyle", wrapStyle: "wrap" },
        enabled: true,
        wrapStyle: "wrap",
      },
      {
        active: false,
        command: { kind: "setWrapStyle", wrapStyle: "clip" },
        enabled: true,
        wrapStyle: "clip",
      },
    ]);

    const center = formatting.horizontalAligns.find((option) => option.align === "center");
    const bottom = formatting.verticalAligns.find((option) => option.verticalAlign === "bottom");
    const wrap = formatting.wrapStyles.find((option) => option.wrapStyle === "wrap");
    expect(session.toolbar.dispatchFormattingCommand(center?.command)).toBe(true);
    expect(session.toolbar.dispatchFormattingCommand(bottom?.command)).toBe(true);
    expect(session.toolbar.dispatchFormattingCommand(wrap?.command)).toBe(true);

    formatting = session.toolbar.getFormattingModel().formatting;
    expect(formatting.activeCellFormat).toMatchObject({
      align: "center",
      verticalAlign: "bottom",
      wrapStyle: "wrap",
    });
    expect(formatting.horizontalAligns.find((option) => option.align === "center")?.active).toBe(true);
    expect(formatting.verticalAligns.find((option) => option.verticalAlign === "bottom")?.active).toBe(true);
    expect(formatting.wrapStyles.find((option) => option.wrapStyle === "wrap")?.active).toBe(true);

    expect(session.toolbar.dispatchFormattingCommand({ kind: "setWrapStyle", wrapStyle: "balance" })).toBe(false);
  });

  it("creates cell display helpers for renderer cell reads", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "42");
    session.toolbar.formatSelectedCells({ textColor: "#123456" });
    const cell = engine.getCellData(sheetId, 0, 0);

    const resolveDisplay = session.grid.createCellDisplayResolver();
    const display = resolveDisplay(cell);

    expect(display.text).toBe("42");
    expect(session.grid.getCellDisplayTextAlign(cell)).toBe("right");
    expect(session.grid.getCellDisplayTextColor(cell, display)).toBe("#123456");
  });

  it("replaces the selected editor range when inserting text", () => {
    session.editor.startEditing("=SUM()");
    session.editor.setEditorSelection(5, 5);
    session.editor.insertText("A1");

    expect(session.getState()).toMatchObject({
      editValue: "=SUM(A1)",
      editorSelectionStart: 7,
      editorSelectionEnd: 7,
    });
  });

  it("navigates and extends selections without entering edit mode", () => {
    session.selection.navigate("right");
    session.selection.navigate("down");

    expect(session.getState().selection.activeCell).toEqual({ row: 1, col: 1 });
    expect(session.getState().editingCell).toBeNull();

    session.selection.navigate("left", true);
    expect(session.getState().selection).toEqual({
      activeCell: { row: 1, col: 1 },
      ranges: [
        {
          start: { row: 1, col: 1 },
          end: { row: 1, col: 0 },
        },
      ],
    });
  });

  it("freezes panes from the active cell and records document history", () => {
    session.selection.setActiveCell({ row: 3, col: 2 });

    expect(session.toolbar.freezePanesAtActiveCell()).toBe(true);
    expect(engine.getState().sheets[activeSheetId(session)]).toMatchObject({
      frozenRows: 3,
      frozenColumns: 2,
    });

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getState().sheets[activeSheetId(session)]).toMatchObject({
      frozenRows: 0,
      frozenColumns: 0,
    });

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getState().sheets[activeSheetId(session)]).toMatchObject({
      frozenRows: 3,
      frozenColumns: 2,
    });

    expect(session.toolbar.unfreezePanes()).toBe(true);
    expect(engine.getState().sheets[activeSheetId(session)]).toMatchObject({
      frozenRows: 0,
      frozenColumns: 0,
    });
  });

  it("tracks multiple disjoint ranges and extends the most recent range", () => {
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.selection.addRange({ row: 2, col: 2 });
    session.selection.extend({ row: 3, col: 3 });

    expect(session.getState().selection).toEqual({
      activeCell: { row: 2, col: 2 },
      ranges: [
        {
          start: { row: 0, col: 0 },
          end: { row: 0, col: 1 },
        },
        {
          start: { row: 2, col: 2 },
          end: { row: 3, col: 3 },
        },
      ],
    });
  });

  it("proxies history operations through the session API", () => {
    session.editor.insertText("5");
    session.editor.commitEdit();

    expect(cellValue(engine, session, 0, 0)).toBe(5);

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getCellData(activeSheetId(session), 0, 0)).toBeUndefined();

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(cellValue(engine, session, 0, 0)).toBe(5);
  });

  it("builds formulas from direct session reference commands", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 1, 1, "42");

    session.editor.startEditing("+");
    session.editor.insertFormulaRef({ row: 1, col: 1 });
    session.editor.finishFormulaRef();
    session.editor.commitEdit();

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("=B2");
    expect(cellValue(engine, session, 0, 0)).toBe(42);
  });

  it("uses structured references when inserting table formula refs", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "3");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "7");
    expect(engine.createTableFromRange(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 2 },
      },
      { name: "SalesData" },
    )).not.toBeNull();

    session.selection.setActiveCell({ row: 1, col: 2 });
    session.editor.startEditing("=");
    session.editor.insertFormulaRef({ row: 1, col: 1 });

    expect(session.getState().editValue).toBe("=[@Qty]");

    session.editor.finishFormulaRef();
    session.editor.commitEdit();

    expect(engine.getCellData(sheetId, 1, 2)?.input).toBe("=[@Qty]");
    expect(cellValue(engine, session, 1, 2)).toBe(3);
  });

  it("extracts structured table refs for formula highlighting", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "3");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "7");
    expect(engine.createTableFromRange(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 2 },
      },
      { name: "SalesData" },
    )).not.toBeNull();

    session.selection.setActiveCell({ row: 1, col: 2 });
    session.editor.startEditing("=[@Qty]+SUM(SalesData[Qty])");

    expect(session.editor.getFormulaRefs()).toMatchObject([
      {
        label: "[@Qty]",
        cells: [{ row: 1, col: 1 }],
      },
      {
        label: "SalesData[Qty]",
        cells: [
          { row: 1, col: 1 },
          { row: 2, col: 1 },
        ],
      },
    ]);
  });

  it("extracts structured table spans and special-name refs for formula highlighting", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Sales Amount");
    engine.setCellInput(sheetId, 0, 2, "Tax %");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 1, 2, "1");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "20");
    engine.setCellInput(sheetId, 2, 2, "2");
    expect(engine.createTableFromRange(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 2 },
      },
      { name: "SalesData" },
    )).not.toBeNull();

    session.selection.setActiveCell({ row: 1, col: 2 });
    session.editor.startEditing("=[@[Sales Amount]]+SUM(SalesData[[#Data],[Sales Amount]:[Tax %]])");

    expect(session.editor.getFormulaRefs()).toMatchObject([
      {
        label: "[@[Sales Amount]]",
        cells: [{ row: 1, col: 1 }],
      },
      {
        label: "SalesData[[#Data],[Sales Amount]:[Tax %]]",
        cells: [
          { row: 1, col: 1 },
          { row: 1, col: 2 },
          { row: 2, col: 1 },
          { row: 2, col: 2 },
        ],
      },
    ]);
  });

  it("uses visible table bounds for structured ref formula highlighting", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "3");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "7");
    const table = engine.createTableFromRange(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 2 },
      },
      { name: "SalesData" },
    );
    expect(table).not.toBeNull();
    expect(engine.setTableStyleOptions(table!.id, { showHeaderRow: false })).not.toBeNull();

    session.selection.setActiveCell({ row: 0, col: 2 });
    session.editor.startEditing("=[Qty]");
    expect(session.editor.getFormulaRefs()).toEqual([]);

    session.selection.setActiveCell({ row: 1, col: 2 });
    session.editor.startEditing("=SUM(SalesData[#All])+SUM(SalesData[#Headers])");

    expect(session.editor.getFormulaRefs()).toMatchObject([
      {
        label: "SalesData[#All]",
        cells: [
          { row: 1, col: 0 },
          { row: 1, col: 1 },
          { row: 1, col: 2 },
          { row: 2, col: 0 },
          { row: 2, col: 1 },
          { row: 2, col: 2 },
        ],
      },
    ]);
  });

  it("serves and applies structured table autocomplete suggestions", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 0, 2, "Amount");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "3");
    expect(engine.createTableFromRange(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 1, col: 2 },
      },
      { name: "SalesData" },
    )).not.toBeNull();

    session.selection.setActiveCell({ row: 1, col: 2 });
    session.editor.startEditing("=[@");
    session.editor.setEditorSelection(3, 3);

    const currentRowResult = session.editor.getFormulaAutocompleteResult();
    expect(currentRowResult?.suggestions).toContainEqual(expect.objectContaining({
      kind: "tableColumn",
      label: "Qty",
      detail: "",
      insertText: "[@Qty]",
    }));
    const qtyIndex = currentRowResult?.suggestions.findIndex((suggestion) =>
      suggestion.label === "Qty"
    ) ?? -1;
    expect(qtyIndex).toBeGreaterThanOrEqual(0);
    expect(session.editor.applyFormulaAutocomplete(qtyIndex)).toBe(true);
    expect(session.getState()).toMatchObject({
      editValue: "=[@Qty]",
      editorSelectionStart: 7,
      editorSelectionEnd: 7,
    });

    session.selection.setActiveCell({ row: 4, col: 0 });
    session.editor.startEditing("=SalesData[");
    session.editor.setEditorSelection(11, 11);

    const tableResult = session.editor.getFormulaAutocompleteResult();
    expect(tableResult?.suggestions).toContainEqual(expect.objectContaining({
      kind: "structuredReference",
      label: "@ - This Row",
      detail: "",
      insertText: "SalesData[@",
      continueAutocomplete: true,
    }));
    expect(tableResult?.suggestions).toContainEqual(expect.objectContaining({
      kind: "tableColumn",
      label: "Qty",
      detail: "",
      insertText: "SalesData[Qty]",
    }));
    const thisRowIndex = tableResult?.suggestions.findIndex((suggestion) =>
      suggestion.label === "@ - This Row"
    ) ?? -1;
    expect(thisRowIndex).toBeGreaterThanOrEqual(0);
    expect(session.editor.applyFormulaAutocomplete(thisRowIndex)).toBe(true);
    expect(session.getState()).toMatchObject({
      editValue: "=SalesData[@",
      editorSelectionStart: 12,
      editorSelectionEnd: 12,
    });

    const explicitCurrentRowResult = session.editor.getFormulaAutocompleteResult();
    expect(explicitCurrentRowResult?.suggestions).toContainEqual(expect.objectContaining({
      kind: "tableColumn",
      label: "Qty",
      detail: "",
      insertText: "SalesData[@Qty]",
    }));
    const explicitQtyIndex = explicitCurrentRowResult?.suggestions.findIndex((suggestion) =>
      suggestion.label === "Qty"
    ) ?? -1;
    expect(explicitQtyIndex).toBeGreaterThanOrEqual(0);
    expect(session.editor.applyFormulaAutocomplete(explicitQtyIndex)).toBe(true);
    expect(session.getState()).toMatchObject({
      editValue: "=SalesData[@Qty]",
      editorSelectionStart: 16,
      editorSelectionEnd: 16,
    });
  });

  it("uses structured table columns when extending formula refs over table columns", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Product");
    engine.setCellInput(sheetId, 0, 1, "Qty");
    engine.setCellInput(sheetId, 1, 0, "Tea");
    engine.setCellInput(sheetId, 1, 1, "3");
    engine.setCellInput(sheetId, 2, 0, "Coffee");
    engine.setCellInput(sheetId, 2, 1, "7");
    expect(engine.createTableFromRange(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 1 },
      },
      { name: "SalesData" },
    )).not.toBeNull();

    session.selection.setActiveCell({ row: 4, col: 0 });
    session.editor.startEditing("=SUM(");
    session.editor.insertFormulaRef({ row: 1, col: 1 });
    expect(session.getState().editValue).toBe("=SUM(B2");

    session.editor.extendFormulaRef({ row: 2, col: 1 });
    expect(session.getState().editValue).toBe("=SUM(SalesData[Qty]");

    session.editor.finishFormulaRef();
    session.editor.setEditValue(`${session.getState().editValue})`);
    session.editor.commitEdit();

    expect(engine.getCellData(sheetId, 4, 0)?.input).toBe("=SUM(SalesData[Qty])");
    expect(cellValue(engine, session, 4, 0)).toBe(10);
  });

  it("uses arrow navigation to insert and extend formula references", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 1, 0, "10");
    engine.setCellInput(sheetId, 2, 0, "15");
    session.selection.setActiveCell({ row: 3, col: 0 });
    session.editor.startEditing("=(");

    session.selection.navigate("up");
    expect(session.getState().editValue).toBe("=(A3");

    session.selection.navigate("up", true);
    expect(session.getState().editValue).toBe("=(A3:A2");

    session.editor.finishFormulaRef();
    session.editor.setEditValue("=(A3+A2)");
    session.editor.commitEdit();

    expect(cellValue(engine, session, 3, 0)).toBe(25);
  });

  it("copies and pastes through the session clipboard API", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "A");
    engine.setCellInput(sheetId, 0, 1, "B");

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    session.selection.setActiveCell({ row: 2, col: 2 });
    session.clipboard.paste();

    expect(cellValue(engine, session, 2, 2)).toBe("A");
    expect(cellValue(engine, session, 2, 3)).toBe("B");
    expect(session.getState().selection).toEqual({
      activeCell: { row: 2, col: 2 },
      ranges: [
        {
          start: { row: 2, col: 2 },
          end: { row: 2, col: 3 },
        },
      ],
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);
  });

  it("dispatches toolbar history and clipboard command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "A");

    session.selection.setActiveCell({ row: 0, col: 0 });
    expect(session.toolbar.dispatchHistoryClipboardCommand({ kind: "copy" })).toEqual({
      clipboardText: "A",
      handled: true,
    });
    expect(session.getState()).toMatchObject({
      clipboardMode: "copy",
      clipboardOverlayVisible: true,
    });

    session.selection.setActiveCell({ row: 1, col: 0 });
    expect(session.toolbar.dispatchHistoryClipboardCommand({ kind: "paste" })).toEqual({
      handled: true,
    });
    expect(cellValue(engine, session, 1, 0)).toBe("A");
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    session.selection.setActiveCell({ row: 2, col: 0 });
    expect(session.toolbar.dispatchHistoryClipboardCommand({
      kind: "pasteText",
      text: "B",
    })).toEqual({ handled: true });
    expect(cellValue(engine, session, 2, 0)).toBe("B");

    expect(session.toolbar.dispatchHistoryClipboardCommand({ kind: "undo" })).toEqual({
      handled: true,
    });
    expect(cellValue(engine, session, 2, 0)).toBeNull();
    expect(session.toolbar.dispatchHistoryClipboardCommand({ kind: "redo" })).toEqual({
      handled: true,
    });
    expect(cellValue(engine, session, 2, 0)).toBe("B");

    session.editor.startEditing("=");
    expect(session.toolbar.dispatchHistoryClipboardCommand({ kind: "copy" })).toEqual({
      handled: false,
    });
    expect(session.toolbar.dispatchHistoryClipboardCommand({
      kind: "pasteSpecial",
      mode: "unsupported",
    })).toEqual({ handled: false });
  });

  it("cuts and pastes across sheets", () => {
    const sourceSheetId = activeSheetId(session);
    session.sheets.addSheet();
    const targetSheetId = activeSheetId(session);
    session.sheets.setActiveSheet(sourceSheetId);
    engine.setCellInput(sourceSheetId, 0, 0, "42");
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.cut();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    session.sheets.setActiveSheet(targetSheetId);
    session.selection.setActiveCell({ row: 2, col: 2 });
    session.clipboard.paste();

    expect(unwrapCellValue(engine.getCellData(targetSheetId, 2, 2)?.value ?? null)).toBe(42);
    expect(engine.getCellData(sourceSheetId, 0, 0)).toBeUndefined();
    expect(session.getState().clipboardOverlayVisible).toBe(false);
  });

  it("dispatches sheet tab command descriptors", () => {
    const firstSheetId = activeSheetId(session);
    expect(session.sheets.getTabsModel()).toEqual({
      activeSheetId: firstSheetId,
      sheetTabs: [
        {
          id: firstSheetId,
          name: "Sheet1",
        },
      ],
    });
    expect(session.sheets.getMoveCopyModel(firstSheetId)).toEqual({
      canMove: false,
      defaultTargetIndex: 1,
      positions: [
        { beforeSheetId: firstSheetId, beforeSheetName: "Sheet1", targetIndex: 0 },
        { targetIndex: 1 },
      ],
      sheetId: firstSheetId,
      sheetName: "Sheet1",
    });
    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.sheets.dispatch({ kind: "addSheet" })).toBe(true);
    const secondSheetId = activeSheetId(session);
    expect(secondSheetId).not.toBe(firstSheetId);
    expect(session.sheets.getTabsModel()).toEqual({
      activeSheetId: secondSheetId,
      sheetTabs: [
        {
          id: firstSheetId,
          name: "Sheet1",
        },
        {
          id: secondSheetId,
          name: "Sheet2",
        },
      ],
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.sheets.dispatch({
      kind: "renameSheet",
      sheetId: secondSheetId,
      name: "Input",
    })).toBe(true);
    expect(engine.getSheet(secondSheetId)?.name).toBe("Input");
    expect(session.sheets.getTabsModel().sheetTabs[1]).toEqual({
      id: secondSheetId,
      name: "Input",
    });

    expect(session.sheets.dispatch({ kind: "addSheet" })).toBe(true);
    const thirdSheetId = activeSheetId(session);
    expect(session.sheets.dispatch({
      kind: "moveSheet",
      sheetId: thirdSheetId,
      targetIndex: 0,
    })).toBe(true);
    expect(session.sheets.getTabsModel().sheetTabs.map((sheet) => sheet.id)).toEqual([
      thirdSheetId,
      firstSheetId,
      secondSheetId,
    ]);

    expect(session.sheets.dispatch({
      kind: "setActiveSheet",
      sheetId: firstSheetId,
    })).toBe(true);
    expect(activeSheetId(session)).toBe(firstSheetId);

    session.clipboard.copy();
    expect(session.sheets.dispatch({
      kind: "removeSheet",
      sheetId: secondSheetId,
    })).toBe(true);
    expect(engine.getSheet(secondSheetId)).toBeUndefined();
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.sheets.dispatch({
      kind: "setActiveSheet",
      sheetId: secondSheetId,
    })).toBe(false);
    expect(session.sheets.dispatch({
      kind: "renameSheet",
      sheetId: firstSheetId,
      name: 42,
    })).toBe(false);
    expect(session.sheets.dispatch({
      kind: "moveSheet",
      sheetId: firstSheetId,
      targetIndex: 1.5,
    })).toBe(false);
  });

  it("records mutating sheet commands in session history", () => {
    const firstSheetId = activeSheetId(session);
    const secondSheetId = session.sheets.addSheet();
    const thirdSheetId = session.sheets.addSheet();
    const originalOrder = [firstSheetId, secondSheetId, thirdSheetId];

    expect(session.sheets.moveSheet(thirdSheetId, 0)).toBe(true);
    expect(engine.getState().sheetOrder).toEqual([
      thirdSheetId,
      firstSheetId,
      secondSheetId,
    ]);
    session.undo();
    expect(engine.getState().sheetOrder).toEqual(originalOrder);
    session.redo();
    expect(engine.getState().sheetOrder).toEqual([
      thirdSheetId,
      firstSheetId,
      secondSheetId,
    ]);

    expect(session.sheets.renameSheet(secondSheetId, "Input")).toBe(true);
    session.undo();
    expect(engine.getSheet(secondSheetId)?.name).toBe("Sheet2");
    session.redo();
    expect(engine.getSheet(secondSheetId)?.name).toBe("Input");

    expect(session.sheets.removeSheet(secondSheetId)).toBe(true);
    session.undo();
    expect(engine.getState().sheetOrder).toEqual([
      thirdSheetId,
      firstSheetId,
      secondSheetId,
    ]);

    const addedSheetId = session.sheets.addSheet();
    session.undo();
    expect(engine.getSheet(addedSheetId)).toBeUndefined();
  });

  it("exposes durable tab colors through semantic commands and one-step history", () => {
    const sheetId = activeSheetId(session);
    expect(session.sheets.getTabColorModel(sheetId)).toEqual({
      color: undefined,
      sheetId,
      sheetName: "Sheet1",
    });

    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    expect(session.sheets.dispatch({
      kind: "setSheetTabColor",
      color: "#AbC",
      sheetId,
    })).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);
    expect(session.sheets.getTabColorModel(sheetId)).toEqual({
      color: "#aabbcc",
      sheetId,
      sheetName: "Sheet1",
    });
    expect(session.sheets.getTabsModel().sheetTabs[0]).toEqual({
      color: "#aabbcc",
      id: sheetId,
      name: "Sheet1",
    });

    session.undo();
    expect(engine.getSheetTabColor(sheetId)).toBeUndefined();
    session.redo();
    expect(engine.getSheetTabColor(sheetId)).toBe("#aabbcc");

    expect(session.sheets.dispatch({ kind: "setSheetTabColor", sheetId })).toBe(true);
    expect(session.sheets.getTabsModel().sheetTabs[0]).toEqual({
      id: sheetId,
      name: "Sheet1",
    });
    session.undo();
    expect(engine.getSheetTabColor(sheetId)).toBe("#aabbcc");

    expect(session.sheets.dispatch({
      kind: "setSheetTabColor",
      color: 42,
      sheetId,
    })).toBe(false);
    expect(session.sheets.getTabColorModel("missing-sheet")).toBeNull();
  });

  it("duplicates and moves or copies sheets through one-step session commands", () => {
    const firstSheetId = activeSheetId(session);
    expect(session.sheets.renameSheet(firstSheetId, "Budget")).toBe(true);
    engine.setCellInput(firstSheetId, 0, 0, "42");
    const secondSheetId = session.sheets.addSheet();
    expect(session.sheets.renameSheet(secondSheetId, "Planning")).toBe(true);

    expect(session.sheets.getMoveCopyModel(firstSheetId)).toEqual({
      canMove: true,
      defaultTargetIndex: 2,
      positions: [
        { beforeSheetId: firstSheetId, beforeSheetName: "Budget", targetIndex: 0 },
        { beforeSheetId: secondSheetId, beforeSheetName: "Planning", targetIndex: 1 },
        { targetIndex: 2 },
      ],
      sheetId: firstSheetId,
      sheetName: "Budget",
    });

    expect(session.sheets.dispatch({
      kind: "duplicateSheet",
      sheetId: firstSheetId,
      targetIndex: 1,
    })).toBe(true);
    const copiedSheetId = activeSheetId(session);
    expect(engine.getState().sheetOrder).toEqual([
      firstSheetId,
      copiedSheetId,
      secondSheetId,
    ]);
    expect(engine.getSheet(copiedSheetId)?.name).toBe("Budget (2)");
    expect(unwrapCellValue(engine.getCellData(copiedSheetId, 0, 0)?.value ?? null)).toBe(42);

    session.undo();
    expect(engine.getSheet(copiedSheetId)).toBeUndefined();
    expect(activeSheetId(session)).toBe(firstSheetId);
    session.redo();
    expect(engine.getState().sheetOrder).toEqual([
      firstSheetId,
      copiedSheetId,
      secondSheetId,
    ]);
    expect(activeSheetId(session)).toBe(firstSheetId);

    expect(session.sheets.dispatch({
      kind: "moveOrCopySheet",
      copy: false,
      sheetId: secondSheetId,
      targetIndex: 0,
    })).toBe(true);
    expect(engine.getState().sheetOrder).toEqual([
      secondSheetId,
      firstSheetId,
      copiedSheetId,
    ]);

    expect(session.sheets.dispatch({
      kind: "moveOrCopySheet",
      copy: true,
      sheetId: secondSheetId,
      targetIndex: 3,
    })).toBe(true);
    const planningCopyId = activeSheetId(session);
    expect(engine.getState().sheetOrder).toEqual([
      secondSheetId,
      firstSheetId,
      copiedSheetId,
      planningCopyId,
    ]);
    expect(engine.getSheet(planningCopyId)?.name).toBe("Planning (2)");
    expect(session.sheets.dispatch({
      kind: "moveOrCopySheet",
      copy: false,
      sheetId: firstSheetId,
      targetIndex: 1,
    })).toBe(false);
  });

  it("hides and unhides sheets through semantic commands with a visible recovery path", () => {
    const firstSheetId = activeSheetId(session);
    expect(session.sheets.renameSheet(firstSheetId, "Inputs")).toBe(true);
    engine.setCellInput(firstSheetId, 0, 0, "42");
    const secondSheetId = session.sheets.addSheet();
    expect(session.sheets.renameSheet(secondSheetId, "Report")).toBe(true);
    engine.setCellInput(secondSheetId, 0, 0, "=Inputs!A1");
    const thirdSheetId = session.sheets.addSheet();
    expect(session.sheets.renameSheet(thirdSheetId, "Notes")).toBe(true);

    expect(session.sheets.dispatch({ kind: "hideSheet", sheetId: thirdSheetId })).toBe(true);
    expect(activeSheetId(session)).toBe(secondSheetId);
    expect(session.sheets.getTabsModel().sheetTabs.map((sheet) => sheet.id)).toEqual([
      firstSheetId,
      secondSheetId,
    ]);
    expect(session.sheets.getVisibilityModel()).toEqual({
      canHideSheet: true,
      hiddenSheets: [{ id: thirdSheetId, name: "Notes" }],
    });
    session.printing.setScope("workbook");
    expect(session.printing.getReadModel().sheets.map((sheet) => sheet.sheetId)).toEqual([
      firstSheetId,
      secondSheetId,
    ]);
    expect(session.pivotTables.getInsertReadModel().destinationSheets.map((sheet) => sheet.id))
      .toEqual([firstSheetId, secondSheetId]);
    expect(session.sheets.setActiveSheet(thirdSheetId)).toBe(false);
    expect(session.goTo.goTo("Notes!A1")).toEqual({ ok: false, code: "unknownSheet" });
    expect(unwrapCellValue(engine.getCellData(secondSheetId, 0, 0)?.value ?? null)).toBe(42);

    expect(session.sheets.dispatch({ kind: "hideSheet", sheetId: firstSheetId })).toBe(true);
    expect(session.sheets.getVisibilityModel()).toEqual({
      canHideSheet: false,
      hiddenSheets: [
        { id: firstSheetId, name: "Inputs" },
        { id: thirdSheetId, name: "Notes" },
      ],
    });
    expect(session.sheets.hideSheet(secondSheetId)).toBe(false);
    expect(engine.removeSheet(secondSheetId)).toBe(false);

    expect(session.sheets.dispatch({ kind: "unhideSheet", sheetId: firstSheetId })).toBe(true);
    expect(session.sheets.getTabsModel().sheetTabs.map((sheet) => sheet.id)).toEqual([
      firstSheetId,
      secondSheetId,
    ]);
    expect(session.sheets.getVisibilityModel().hiddenSheets).toEqual([
      { id: thirdSheetId, name: "Notes" },
    ]);
    expect(session.sheets.unhideSheet(firstSheetId)).toBe(false);

    session.undo();
    expect(engine.getSheetVisibility(firstSheetId)).toBe("hidden");
    session.redo();
    expect(engine.getSheetVisibility(firstSheetId)).toBe("visible");
  });

  it("moves visible tabs without disturbing hidden sheet ownership", () => {
    const firstSheetId = activeSheetId(session);
    const secondSheetId = session.sheets.addSheet();
    const thirdSheetId = session.sheets.addSheet();
    expect(session.sheets.hideSheet(firstSheetId)).toBe(true);

    expect(session.sheets.getMoveCopyModel(thirdSheetId)).toEqual({
      canMove: true,
      defaultTargetIndex: 0,
      positions: [
        { beforeSheetId: secondSheetId, beforeSheetName: "Sheet2", targetIndex: 1 },
        { beforeSheetId: thirdSheetId, beforeSheetName: "Sheet3", targetIndex: 2 },
        { targetIndex: 3 },
      ],
      sheetId: thirdSheetId,
      sheetName: "Sheet3",
    });
    expect(session.sheets.moveSheet(thirdSheetId, 0)).toBe(true);
    expect(engine.getState().sheetOrder).toEqual([
      firstSheetId,
      thirdSheetId,
      secondSheetId,
    ]);
    expect(session.sheets.getTabsModel().sheetTabs.map((sheet) => sheet.id)).toEqual([
      thirdSheetId,
      secondSheetId,
    ]);

    expect(session.sheets.unhideSheet(firstSheetId)).toBe(true);
    expect(session.sheets.hideSheet(thirdSheetId)).toBe(true);
    expect(session.sheets.moveOrCopySheet(firstSheetId, 2, false)).toBe(false);
    expect(engine.getState().sheetOrder).toEqual([
      firstSheetId,
      thirdSheetId,
      secondSheetId,
    ]);
  });

  it("dispatches Go To command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 4, 2, "target");
    expect(session.goTo.getDialogModel()).toEqual({
      namedRangeNames: [],
      recentTargets: [],
    });
    session.selection.setRange({ row: 1, col: 1 }, { row: 1, col: 1 });
    expect(session.goTo.defineNamedRange("Revenue")).toBe(true);
    session.selection.setRange({ row: 2, col: 2 }, { row: 2, col: 2 });
    expect(session.goTo.defineNamedRange("Budget")).toBe(true);
    expect(session.goTo.getDialogModel()).toEqual({
      namedRangeNames: ["Budget", "Revenue"],
      recentTargets: [],
    });
    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.goTo.dispatch({
      kind: "goTo",
      target: "C5",
    })).toMatchObject({ ok: true });
    expect(session.getState().selection).toMatchObject({
      activeCell: { row: 4, col: 2 },
      ranges: [{ start: { row: 4, col: 2 }, end: { row: 4, col: 2 } }],
    });
    expect(session.goTo.getDialogModel().recentTargets).toEqual(["C5"]);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    session.selection.setActiveCell({ row: 0, col: 0 });
    expect(session.goTo.dispatch({
      kind: "goToSpecial",
      specialKind: "lastCell",
    })).toMatchObject({ ok: true });
    expect(session.getState().selection.activeCell).toEqual({ row: 4, col: 2 });
    expect(session.goTo.getDialogModel().recentTargets).toEqual(["C5"]);

    expect(session.goTo.dispatch({
      kind: "goToSpecial",
      specialKind: "comments",
    })).toEqual({ ok: false, code: "invalidReference" });
    expect(session.goTo.dispatch({
      kind: "goTo",
      target: 123,
    })).toEqual({ ok: false, code: "invalidReference" });
  });

  it("dispatches name-box command descriptors", () => {
    const sheetId = activeSheetId(session);
    session.selection.setRange({ row: 1, col: 1 }, { row: 2, col: 2 });
    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.goTo.dispatchNameBoxCommand({
      kind: "commitNameBoxValue",
      value: " Budget ",
    })).toEqual({ ok: true, mode: "defineNamedRange" });
    expect(engine.getNamedRange("Budget")).toMatchObject({
      sheetId,
      start: { row: 1, col: 1 },
      end: { row: 2, col: 2 },
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    session.clipboard.copy();
    expect(session.goTo.dispatchNameBoxCommand({
      kind: "commitNameBoxValue",
      value: "Budget",
    })).toEqual({ ok: true, mode: "noop" });
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.goTo.dispatchNameBoxCommand({
      kind: "commitNameBoxValue",
      value: "D4",
    })).toEqual({ ok: true, mode: "goTo" });
    expect(session.getState().selection).toMatchObject({
      activeCell: { row: 3, col: 3 },
      ranges: [{ start: { row: 3, col: 3 }, end: { row: 3, col: 3 } }],
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    expect(session.goTo.dispatchNameBoxCommand({
      kind: "commitNameBoxValue",
      value: "1 invalid",
    })).toEqual({ ok: false, code: "unknownName" });
    expect(session.goTo.dispatchNameBoxCommand({
      kind: "commitNameBoxValue",
      value: 123,
    })).toEqual({ ok: false, code: "invalidReference" });
  });

  it("dispatches Find dialog command descriptors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "old");
    engine.setCellInput(sheetId, 1, 0, "old");
    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.find.dispatch({
      kind: "findAll",
      options: { query: "old" },
    })).toHaveLength(2);
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    expect(session.find.dispatch({
      kind: "findNext",
      options: { query: "old" },
    })).toMatchObject({
      ok: true,
      match: { row: 1, col: 0 },
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    session.clipboard.copy();
    expect(session.find.dispatch({
      kind: "replaceAll",
      options: { query: "old", replacement: "new" },
    })).toEqual({
      ok: true,
      replacementCount: 2,
    });
    expect(session.getState().clipboardOverlayVisible).toBe(false);
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("new");
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("new");

    session.clipboard.copy();
    const [firstMatch] = session.find.dispatch({
      kind: "findAll",
      options: { query: "new" },
    });
    expect(firstMatch).toBeDefined();
    expect(session.find.dispatch({
      kind: "selectFindMatch",
      match: firstMatch!,
    })).toBe(true);
    expect(session.getState().selection.activeCell).toEqual({ row: 0, col: 0 });
    expect(session.getState().clipboardOverlayVisible).toBe(false);
  });

  it("dispatches conditional-format rule command descriptors through the conditional formats facet", () => {
    const sheetId = activeSheetId(session);
    session.clipboard.copy();
    expect(session.conditionalFormats.dispatchRuleCommand({
      kind: "addGreaterThanConditionalFormatRule",
      value: 10,
      format: { bgColor: "#fce8e6" },
    })).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    const rule = engine.getSheet(sheetId)?.conditionalFormats?.[0];
    expect(rule).toBeDefined();

    session.clipboard.copy();
    expect(session.conditionalFormats.dispatchRuleCommand({
      kind: "updateGreaterThanConditionalFormatRule",
      ruleId: rule!.id,
      value: 20,
      format: { textColor: "#0b8043" },
    })).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    session.clipboard.copy();
    expect(session.conditionalFormats.dispatchRuleCommand({
      kind: "duplicateConditionalFormatRule",
      ruleId: rule!.id,
    })).toBe(true);
    expect(engine.getSheet(sheetId)?.conditionalFormats).toHaveLength(2);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    session.clipboard.copy();
    expect(session.conditionalFormats.dispatchRuleCommand({
      kind: "moveConditionalFormatRule",
      ruleId: rule!.id,
      direction: "down",
    })).toBe(true);
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    session.clipboard.copy();
    expect(session.conditionalFormats.dispatchRuleCommand({
      kind: "clearAllConditionalFormatRules",
    })).toBe(true);
    expect(engine.getSheet(sheetId)?.conditionalFormats ?? []).toHaveLength(0);
    expect(session.getState().clipboardOverlayVisible).toBe(false);
  });

  it("dismisses clipboard overlay without clearing clipboard data", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "A");

    session.clipboard.copy();
    expect(session.getState().clipboard).not.toBeNull();
    expect(session.getState().clipboardOverlayVisible).toBe(true);

    session.clipboard.dismissOverlay();
    expect(session.getState().clipboard).not.toBeNull();
    expect(session.getState().clipboardMode).toBe("copy");
    expect(session.getState().clipboardOverlayVisible).toBe(false);
  });

  it("hides clipboard overlay after undo and redo", () => {
    session.editor.startEditing("123");
    session.editor.commitEdit();

    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(session.getState().clipboardOverlayVisible).toBe(false);

    session.clipboard.copy();
    expect(session.getState().clipboardOverlayVisible).toBe(true);
    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(session.getState().clipboardOverlayVisible).toBe(false);
  });

  it("returns stable cell and merge objects for render selectors", () => {
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "12");

    const storedCell = session.grid.getEffectiveCellData(0, 0);
    const firstCell = session.grid.getStableEffectiveCellData(0, 0);
    const secondCell = session.grid.getStableEffectiveCellData(0, 0, firstCell);
    expect(firstCell).toEqual(storedCell);
    expect(firstCell).not.toBe(storedCell);
    expect(secondCell).toBe(firstCell);

    engine.setCellInput(sheetId, 0, 0, "13");
    expect(session.grid.getStableEffectiveCellData(0, 0, firstCell)).not.toBe(firstCell);

    const firstMerge = session.grid.getStableCellMergeState(1, 1);
    expect(session.grid.getStableCellMergeState(1, 1, firstMerge)).toBe(firstMerge);

    session.selection.setRange({ row: 1, col: 1 }, { row: 1, col: 2 });
    expect(session.toolbar.mergeSelection()).toBe(true);
    const merged = session.grid.getStableCellMergeState(1, 1, firstMerge);
    expect(merged).not.toBe(firstMerge);
    expect(merged.colSpan).toBe(2);
  });

  it("adds, updates, duplicates, deletes, and restores conditional format rules", () => {
    const sheetId = activeSheetId(session);
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.conditionalFormats.addGreaterThanRule(5, { bgColor: "#fce8e6" })).toBe(true);
    const firstRule = engine.getState().sheets[sheetId].conditionalFormats?.[0];
    expect(firstRule).toMatchObject({
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      condition: {
        type: "cellValue",
        operator: "greaterThan",
        value: 5,
      },
      format: { bgColor: "#fce8e6" },
    });
    expect(firstRule?.id).toBeTruthy();

    expect(session.conditionalFormats.updateGreaterThanRule(
      firstRule!.id,
      10,
      { textColor: "#0b8043" },
      [{ start: { row: 2, col: 0 }, end: { row: 3, col: 0 } }],
    )).toBe(true);
    expect(engine.getState().sheets[sheetId].conditionalFormats?.[0]).toMatchObject({
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 3, col: 0 } }],
      condition: {
        type: "cellValue",
        operator: "greaterThan",
        value: 10,
      },
      format: { textColor: "#0b8043" },
    });

    expect(session.conditionalFormats.duplicateRule(firstRule!.id)).toBe(true);
    expect(engine.getState().sheets[sheetId].conditionalFormats).toHaveLength(2);

    expect(session.conditionalFormats.deleteRule(firstRule!.id)).toBe(true);
    expect(engine.getState().sheets[sheetId].conditionalFormats).toHaveLength(1);

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getState().sheets[sheetId].conditionalFormats).toHaveLength(2);
  });
});
