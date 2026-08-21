import { describe, expect, it } from "vitest";
import type {
  CellCoord,
  ChartRangeReference,
  ChartSheetObjectSpec,
} from "@msheet/core/types";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

const REPLAY_SEEDS = [0x1a2b3c4d, 0x51a7c0de, 0x8badf00d, 0xc001d00d] as const;

function createRandom(seed: number): () => number {
  let state = seed >>> 0;
  return () => {
    state = (Math.imul(state, 1_664_525) + 1_013_904_223) >>> 0;
    return state / 0x1_0000_0000;
  };
}

function clone<T>(value: T): T {
  return JSON.parse(JSON.stringify(value)) as T;
}

function shiftRange(
  reference: ChartRangeReference,
  axis: "column" | "row",
  amount: number,
): ChartRangeReference {
  return {
    ...reference,
    range: {
      start: {
        col: reference.range.start.col + (axis === "column" ? amount : 0),
        row: reference.range.start.row + (axis === "row" ? amount : 0),
      },
      end: {
        col: reference.range.end.col + (axis === "column" ? amount : 0),
        row: reference.range.end.row + (axis === "row" ? amount : 0),
      },
    },
  };
}

function shiftCell(cell: CellCoord, axis: "column" | "row", amount: number): CellCoord {
  return {
    col: cell.col + (axis === "column" ? amount : 0),
    row: cell.row + (axis === "row" ? amount : 0),
  };
}

function captureBubbleSemantics(engine: SpreadsheetEngine, objectId: string) {
  const object = engine.getSheetObject(objectId);
  const data = engine.getResolvedChartData(objectId);
  if (!object || object.kind !== "chart" || !object.chart || !data) {
    throw new Error(`Expected resolved Bubble semantics for ${objectId}.`);
  }
  const readText = (source: { cell: CellCoord; sheetId: string } | undefined) => source
    ? engine.getCellData(source.sheetId, source.cell.row, source.cell.col)?.value
    : undefined;
  return {
    axisTitles: {
      category: readText(object.chart.axes?.primaryCategory?.title?.source),
      value: readText(object.chart.axes?.primaryValue?.title?.source),
    },
    categories: data.categories,
    categoryIndexes: data.categoryIndexes,
    series: data.series.map((series) => ({
      bubbleSizes: series.bubbleSizes,
      name: series.name,
      pointIndexes: series.pointIndexes,
      values: series.values,
      xValues: series.xValues,
    })),
    title: readText(object.chart.titleOptions?.source),
  };
}

function createScenario(seed: number) {
  const random = createRandom(seed);
  const axis = random() < 0.5 ? "row" as const : "column" as const;
  const start = 3 + Math.floor(random() * 3);
  const engine = new SpreadsheetEngine({ cols: 14, persistence: null, rows: 18 });
  const session = new SpreadsheetSession(engine);
  const chartSheetId = session.getState().activeSheetId;
  const dataSheetId = session.sheets.addSheet();
  const range = (lane: number): ChartRangeReference => ({
    range: axis === "row"
      ? { start: { row: start, col: lane }, end: { row: start + 2, col: lane } }
      : { start: { row: lane, col: start }, end: { row: lane, col: start + 2 } },
    sheetId: dataSheetId,
  });
  const labelCell = (offset: number): CellCoord => axis === "row"
    ? { row: start + offset, col: 9 }
    : { row: 9, col: start + offset };
  const [categorySource, xValuesSource, valuesSource, bubbleSizeSource] = [
    range(1),
    range(2),
    range(3),
    range(4),
  ];
  const categories = ["A", "B", "C"];
  const xValues = ["1", "2", "3"];
  const yValues = ["10", "20", "30"];
  const sizes = ["100", "200", "300"];
  for (let index = 0; index < 3; index += 1) {
    for (const [reference, input] of [
      [categorySource, categories[index]],
      [xValuesSource, xValues[index]],
      [valuesSource, yValues[index]],
      [bubbleSizeSource, sizes[index]],
    ] as const) {
      const cell = axis === "row"
        ? { row: reference.range.start.row + index, col: reference.range.start.col }
        : { row: reference.range.start.row, col: reference.range.start.col + index };
      engine.setCellInput(dataSheetId, cell.row, cell.col, input!);
    }
  }
  ["Seeded Bubble", "X axis", "Y axis"].forEach((input, index) => {
    const cell = labelCell(index);
    engine.setCellInput(dataSheetId, cell.row, cell.col, input);
  });
  const chart: ChartSheetObjectSpec = {
    axes: {
      primaryCategory: { title: { source: { cell: labelCell(1), sheetId: dataSheetId } } },
      primaryValue: { title: { source: { cell: labelCell(2), sheetId: dataSheetId } } },
    },
    categorySource,
    series: [{
      bubbleSizeSource,
      nameSource: { cell: labelCell(0), sheetId: dataSheetId },
      valuesSource,
      xValuesSource,
    }],
    titleOptions: { source: { cell: labelCell(0), sheetId: dataSheetId } },
    type: "bubble",
  };
  const object = engine.createChartSheetObject(chartSheetId, {
    anchor: { cell: { row: 1, col: 1 } },
    chart,
  });
  if (!object) throw new Error(`Expected chart creation for seed ${seed}.`);
  return {
    axis,
    chartSheetId,
    dataSheetId,
    engine,
    insertAt: start - 1,
    objectId: object.id,
    session,
  };
}

describe("seeded chart structural reference transformations", () => {
  it.each(REPLAY_SEEDS)("seed %# replays insert/delete, move/undo, and rename/undo", (seed) => {
    const scenario = createScenario(seed);
    const {
      axis,
      chartSheetId,
      dataSheetId,
      engine,
      insertAt,
      objectId,
      session,
    } = scenario;
    const currentChart = engine.getSheetObject(objectId)?.chart;
    const currentData = engine.getResolvedChartData(objectId);
    if (!currentChart?.series?.[0] || !currentData) {
      throw new Error(`Expected non-null Bubble baseline for seed ${seed}.`);
    }
    const baselineChart = clone(currentChart);
    const baselineData = clone(currentData);
    const baselineSeries = baselineChart.series![0]!;
    const baselineSemantics = captureBubbleSemantics(engine, objectId);
    expect(baselineSemantics).toEqual({
      axisTitles: { category: "X axis", value: "Y axis" },
      categories: ["A", "B", "C"],
      categoryIndexes: [0, 1, 2],
      series: [{
        bubbleSizes: [100, 200, 300],
        name: "Seeded Bubble",
        pointIndexes: [0, 1, 2],
        values: [10, 20, 30],
        xValues: [1, 2, 3],
      }],
      title: "Seeded Bubble",
    });

    session.sheets.setActiveSheet(dataSheetId);
    session.selection.setActiveCell(axis === "row"
      ? { row: insertAt, col: 0 }
      : { row: 0, col: insertAt });
    expect(axis === "row"
      ? session.structural.insertRowsAbove()
      : session.structural.insertColumnsLeft()).toBe(true);

    const shifted = engine.getSheetObject(objectId)?.chart;
    expect(shifted?.categorySource).toEqual(shiftRange(baselineChart.categorySource!, axis, 1));
    expect(shifted?.series?.[0]?.xValuesSource)
      .toEqual(shiftRange(baselineSeries.xValuesSource!, axis, 1));
    expect(shifted?.series?.[0]?.valuesSource)
      .toEqual(shiftRange(baselineSeries.valuesSource!, axis, 1));
    expect(shifted?.series?.[0]?.bubbleSizeSource)
      .toEqual(shiftRange(baselineSeries.bubbleSizeSource!, axis, 1));
    expect(shifted?.series?.[0]?.nameSource?.cell)
      .toEqual(shiftCell(baselineSeries.nameSource!.cell, axis, 1));
    expect(shifted?.titleOptions?.source?.cell)
      .toEqual(shiftCell(baselineChart.titleOptions!.source!.cell, axis, 1));
    expect(shifted?.axes?.primaryCategory?.title?.source?.cell)
      .toEqual(shiftCell(baselineChart.axes!.primaryCategory!.title!.source!.cell, axis, 1));
    expect(shifted?.axes?.primaryValue?.title?.source?.cell)
      .toEqual(shiftCell(baselineChart.axes!.primaryValue!.title!.source!.cell, axis, 1));
    expect(captureBubbleSemantics(engine, objectId)).toEqual(baselineSemantics);

    session.undo();
    expect(engine.getSheetObject(objectId)?.chart).toEqual(baselineChart);
    expect(engine.getResolvedChartData(objectId)).toEqual(baselineData);
    expect(captureBubbleSemantics(engine, objectId)).toEqual(baselineSemantics);
    session.redo();
    expect(engine.getSheetObject(objectId)?.chart).toEqual(shifted);
    expect(captureBubbleSemantics(engine, objectId)).toEqual(baselineSemantics);

    session.selection.setActiveCell(axis === "row"
      ? { row: insertAt, col: 0 }
      : { row: 0, col: insertAt });
    expect(axis === "row"
      ? session.structural.deleteRows()
      : session.structural.deleteColumns()).toBe(true);
    expect(engine.getSheetObject(objectId)?.chart).toEqual(baselineChart);
    expect(engine.getResolvedChartData(objectId)).toEqual(baselineData);
    expect(captureBubbleSemantics(engine, objectId)).toEqual(baselineSemantics);
    session.undo();
    expect(engine.getSheetObject(objectId)?.chart).toEqual(shifted);
    expect(captureBubbleSemantics(engine, objectId)).toEqual(baselineSemantics);
    session.redo();
    expect(engine.getSheetObject(objectId)?.chart).toEqual(baselineChart);
    expect(engine.getResolvedChartData(objectId)).toEqual(baselineData);
    expect(captureBubbleSemantics(engine, objectId)).toEqual(baselineSemantics);

    const baselineOrder = [...engine.getState().sheetOrder];
    expect(session.sheets.moveSheet(dataSheetId, 0)).toBe(true);
    expect(engine.getState().sheetOrder[0]).toBe(dataSheetId);
    expect(engine.getSheetObject(objectId)?.chart).toEqual(baselineChart);
    expect(engine.getResolvedChartData(objectId)).toEqual(baselineData);
    expect(captureBubbleSemantics(engine, objectId)).toEqual(baselineSemantics);
    const movedOrder = [...engine.getState().sheetOrder];
    session.undo();
    expect(engine.getState().sheetOrder).toEqual(baselineOrder);
    expect(engine.getSheetObject(objectId)?.chart).toEqual(baselineChart);
    expect(engine.getResolvedChartData(objectId)).toEqual(baselineData);
    expect(captureBubbleSemantics(engine, objectId)).toEqual(baselineSemantics);
    session.redo();
    expect(engine.getState().sheetOrder).toEqual(movedOrder);
    expect(engine.getSheetObject(objectId)?.chart).toEqual(baselineChart);
    expect(engine.getResolvedChartData(objectId)).toEqual(baselineData);
    expect(captureBubbleSemantics(engine, objectId)).toEqual(baselineSemantics);

    const baselineName = engine.getSheet(dataSheetId)?.name;
    const renamedName = `Data ${seed.toString(16)}`;
    expect(session.sheets.renameSheet(dataSheetId, renamedName)).toBe(true);
    expect(engine.getSheet(dataSheetId)?.name).toBe(renamedName);
    expect(engine.getSheetObject(objectId)?.chart).toEqual(baselineChart);
    expect(engine.getResolvedChartData(objectId)).toEqual(baselineData);
    expect(captureBubbleSemantics(engine, objectId)).toEqual(baselineSemantics);
    session.undo();
    expect(engine.getSheet(dataSheetId)?.name).toBe(baselineName);
    expect(engine.getState().sheetOrder).toEqual(movedOrder);
    expect(engine.getSheetObject(objectId)?.chart).toEqual(baselineChart);
    expect(engine.getResolvedChartData(objectId)).toEqual(baselineData);
    expect(captureBubbleSemantics(engine, objectId)).toEqual(baselineSemantics);
    session.redo();
    expect(engine.getSheet(dataSheetId)?.name).toBe(renamedName);
    expect(engine.getState().sheetOrder).toEqual(movedOrder);
    expect(engine.getSheetObject(objectId)?.chart).toEqual(baselineChart);
    expect(engine.getResolvedChartData(objectId)).toEqual(baselineData);
    expect(captureBubbleSemantics(engine, objectId)).toEqual(baselineSemantics);
    expect(engine.getSheetObject(objectId)?.sheetId).toBe(chartSheetId);
  });
});
