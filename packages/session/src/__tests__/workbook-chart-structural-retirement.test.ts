import { describe, expect, it, vi } from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import type {
  CellCoord,
  ChartRangeReference,
  ChartSheetObjectSpec,
} from "@msheet/core/types";
import {createWorkbookSession, type WorkbookSession, type WorkbookSessionCommand} from "../runtime";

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
  reference: {readonly sheetId: string; readonly range?: ChartRangeReference["range"]},
  axis: "column" | "row",
  amount: number,
): ChartRangeReference {
  if (!reference.range) throw Error("Expected the seeded contiguous chart range");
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

function captureBubbleSemantics(session: WorkbookSession, objectId: string) {
  const object = session.snapshot().workbook.object(objectId);
  const data = session.snapshot().workbook.chartData(objectId);
  if (!object || object.kind !== "chart" || !object.chart || !data) {
    throw new Error(`Expected resolved Bubble semantics for ${objectId}.`);
  }
  const readText = (source: { cell: CellCoord; sheetId: string } | undefined) => source
    ? session.snapshot().workbook.cell(source.sheetId, source.cell)?.value
    : undefined;
  return {
    axisTitles: {
      category: readText(object.chart.axes?.primaryCategory?.title?.source),
      value: readText(object.chart.axes?.primaryValue?.title?.source),
    },
    categories: data.categories.map(category => category.text),
    categoryIndexes: data.categories.map(category => category.index),
    series: data.series.map((series) => ({
      bubbleSizes: series.points.map(point => point.bubbleSize?.numericValue),
      name: series.name,
      pointIndexes: series.points.map(point => point.index),
      values: series.points.map(point => point.y.numericValue),
      xValues: series.points.map(point => point.x?.numericValue),
    })),
    title: readText(object.chart.titleOptions?.source),
  };
}

async function createScenario(seed: number) {
  const random = createRandom(seed);
  const axis = random() < 0.5 ? "row" as const : "column" as const;
  const start = 3 + Math.floor(random() * 3);
  const session = createWorkbookSession({cols: 14, rows: 18}, error => {throw error;});
  const chartSheetId = session.snapshot().activeSheetId;
  expect((await session.createSheet("Data")).status).toBe("committed");
  const dataSheetId = session.snapshot().activeSheetId;
  const writes: {row: number; col: number; input: string}[] = [];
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
      writes.push({...cell, input: input!});
    }
  }
  ["Seeded Bubble", "X axis", "Y axis"].forEach((input, index) => {
    const cell = labelCell(index);
    writes.push({...cell, input});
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
  expect((await session.execute({kind: "cells.write", sheetId: dataSheetId, writes})).status).toBe("committed");
  expect((await session.execute({kind: "chart.create", definition: {
    sheetId: chartSheetId, name: "Seeded Bubble", zIndex: 1,
    anchor: {cell: {row: 1, col: 1}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart,
  }})).status).toBe("committed");
  const object = session.snapshot().workbook.objects(chartSheetId)[0];
  return {
    axis,
    chartSheetId,
    dataSheetId,
    insertAt: start - 1,
    objectId: object.id,
    session,
  };
}

describe("seeded chart structural reference transformations", () => {
  it.each(REPLAY_SEEDS)("seed %# replays insert/delete, move/undo, and rename/undo", async (seed) => {
    const scenario = await createScenario(seed);
    const {
      axis,
      chartSheetId,
      dataSheetId,
      insertAt,
      objectId,
      session,
    } = scenario;
    try {
      let beforeDocument = session.snapshot().workbook.document(), afterDocument = beforeDocument;
      const commit = async (command: WorkbookSessionCommand) => {
        const before = session.snapshot(); beforeDocument = before.workbook.document();
        expect((await session.execute(command)).status).toBe("committed");
        afterDocument = session.snapshot().workbook.document();
        expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
      };
      const undo = async () => {await session.undo(); expect(session.snapshot().workbook.document()).toEqual(beforeDocument);};
      const redo = async () => {await session.redo(); expect(session.snapshot().workbook.document()).toEqual(afterDocument);};
      const currentChart = session.snapshot().workbook.object(objectId)?.chart;
      const currentData = session.snapshot().workbook.chartData(objectId);
      if (!currentChart?.series?.[0] || !currentData) {
        throw new Error(`Expected non-null Bubble baseline for seed ${seed}.`);
      }
      const baselineChart = clone(currentChart);
      const baselineData = clone(currentData);
      const baselineSeries = baselineChart.series![0]!;
      const baselineSemantics = captureBubbleSemantics(session, objectId);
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

      session.activateSheet(dataSheetId);
      await commit({kind: "sheet.spliceAxis", sheetId: dataSheetId, axis, operation: "insert", index: insertAt, count: 1});

      const shifted = session.snapshot().workbook.object(objectId)?.chart;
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
      expect(captureBubbleSemantics(session, objectId)).toEqual(baselineSemantics);

      await undo();
      expect(session.snapshot().workbook.object(objectId)?.chart).toEqual(baselineChart);
      expect(session.snapshot().workbook.chartData(objectId)).toEqual(baselineData);
      expect(captureBubbleSemantics(session, objectId)).toEqual(baselineSemantics);
      await redo();
      expect(session.snapshot().workbook.object(objectId)?.chart).toEqual(shifted);
      expect(captureBubbleSemantics(session, objectId)).toEqual(baselineSemantics);

      await commit({kind: "sheet.spliceAxis", sheetId: dataSheetId, axis, operation: "delete", index: insertAt, count: 1});
      expect(session.snapshot().workbook.object(objectId)?.chart).toEqual(baselineChart);
      expect(session.snapshot().workbook.chartData(objectId)).toEqual(baselineData);
      expect(captureBubbleSemantics(session, objectId)).toEqual(baselineSemantics);
      await undo();
      expect(session.snapshot().workbook.object(objectId)?.chart).toEqual(shifted);
      expect(captureBubbleSemantics(session, objectId)).toEqual(baselineSemantics);
      await redo();
      expect(session.snapshot().workbook.object(objectId)?.chart).toEqual(baselineChart);
      expect(session.snapshot().workbook.chartData(objectId)).toEqual(baselineData);
      expect(captureBubbleSemantics(session, objectId)).toEqual(baselineSemantics);

      const baselineOrder = [...session.snapshot().workbook.sheets.map(sheet => sheet.id)];
      await commit({kind: "sheet.moveBefore", sheetId: dataSheetId, beforeSheetId: chartSheetId});
      expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)[0]).toBe(dataSheetId);
      expect(session.snapshot().workbook.object(objectId)?.chart).toEqual(baselineChart);
      expect(session.snapshot().workbook.chartData(objectId)).toEqual(baselineData);
      expect(captureBubbleSemantics(session, objectId)).toEqual(baselineSemantics);
      const movedOrder = [...session.snapshot().workbook.sheets.map(sheet => sheet.id)];
      await undo();
      expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(baselineOrder);
      expect(session.snapshot().workbook.object(objectId)?.chart).toEqual(baselineChart);
      expect(session.snapshot().workbook.chartData(objectId)).toEqual(baselineData);
      expect(captureBubbleSemantics(session, objectId)).toEqual(baselineSemantics);
      await redo();
      expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(movedOrder);
      expect(session.snapshot().workbook.object(objectId)?.chart).toEqual(baselineChart);
      expect(session.snapshot().workbook.chartData(objectId)).toEqual(baselineData);
      expect(captureBubbleSemantics(session, objectId)).toEqual(baselineSemantics);

      const baselineName = session.snapshot().workbook.sheet(dataSheetId).name;
      const renamedName = `Data ${seed.toString(16)}`;
      await commit({kind: "sheet.rename", sheetId: dataSheetId, name: renamedName});
      expect(session.snapshot().workbook.sheet(dataSheetId).name).toBe(renamedName);
      expect(session.snapshot().workbook.object(objectId)?.chart).toEqual(baselineChart);
      expect(session.snapshot().workbook.chartData(objectId)).toEqual(baselineData);
      expect(captureBubbleSemantics(session, objectId)).toEqual(baselineSemantics);
      await undo();
      expect(session.snapshot().workbook.sheet(dataSheetId).name).toBe(baselineName);
      expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(movedOrder);
      expect(session.snapshot().workbook.object(objectId)?.chart).toEqual(baselineChart);
      expect(session.snapshot().workbook.chartData(objectId)).toEqual(baselineData);
      expect(captureBubbleSemantics(session, objectId)).toEqual(baselineSemantics);
      await redo();
      expect(session.snapshot().workbook.sheet(dataSheetId).name).toBe(renamedName);
      expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(movedOrder);
      expect(session.snapshot().workbook.object(objectId)?.chart).toEqual(baselineChart);
      expect(session.snapshot().workbook.chartData(objectId)).toEqual(baselineData);
      expect(captureBubbleSemantics(session, objectId)).toEqual(baselineSemantics);
      expect(session.snapshot().workbook.object(objectId)?.sheetId).toBe(chartSheetId);
    } finally {session.dispose();}
  });
});
