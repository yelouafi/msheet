import { describe, expect, it, vi } from "vitest";
import type {
  ChartCellReference,
  ChartRangeReference,
  ChartSheetObjectSpec,
} from "@msheet/core/types";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {serializeRuntimeXlsxWorkbook, parseRuntimeXlsxWorkbook} from "../runtime";
vi.mock("@msheet/workbook", () => {throw Error("Structural XLSX tests must use the current runtime.");});
import { parseXlsxWorkbook } from "../index";

const STRUCTURAL_SEEDS = [0x1a2b3c4d, 0x8badf00d] as const;
const BUBBLE_CATEGORY_WARNING =
  "Bubble category labels are not represented by the supported XLSX chart model and were omitted during export.";

function createRandom(seed: number): () => number {
  let state = seed >>> 0;
  return () => {
    state = (Math.imul(state, 1_664_525) + 1_013_904_223) >>> 0;
    return state / 0x1_0000_0000;
  };
}

async function createTransformedWorkbook(seed: number) {
  const random = createRandom(seed);
  const axis = random() < 0.5 ? "row" as const : "column" as const;
  const start = 3 + Math.floor(random() * 3);
  const runtime = createWorkbookRuntime({cols: 14, rows: 18}, error => {throw error;});
  try {
    const chartSheetId = "sheet-1", dataSheetId = "sheet-2";
    expect(await runtime.execute({kind: "sheet.create", name: "Sheet2"})).toMatchObject({status: "committed"});
    const range = (lane: number): ChartRangeReference => ({
      range: axis === "row"
        ? { start: { row: start, col: lane }, end: { row: start + 2, col: lane } }
        : { start: { row: lane, col: start }, end: { row: lane, col: start + 2 } },
      sheetId: dataSheetId,
    });
    const labelSource = (offset: number): ChartCellReference => ({
      cell: axis === "row"
        ? { row: start + offset, col: 9 }
        : { row: 9, col: start + offset },
      sheetId: dataSheetId,
    });
    const [categorySource, xValuesSource, valuesSource, bubbleSizeSource] = [
      range(1),
      range(2),
      range(3),
      range(4),
    ];
    const chart: ChartSheetObjectSpec = {
      axes: {
        primaryCategory: { title: { source: labelSource(1) } },
        primaryValue: { title: { source: labelSource(2) } },
      },
      categorySource,
      series: [{
        bubbleSizeSource,
        nameSource: labelSource(0),
        valuesSource,
        xValuesSource,
      }],
      showTitle: true,
      titleOptions: { source: labelSource(0) },
      type: "bubble",
    };
    for (let index = 0; index < 3; index += 1) {
      for (const [reference, input] of [
        [categorySource, ["A", "B", "C"][index]],
        [xValuesSource, ["1", "2", "3"][index]],
        [valuesSource, ["10", "20", "30"][index]],
        [bubbleSizeSource, ["100", "200", "300"][index]],
      ] as const) {
        const cell = axis === "row"
          ? { row: reference.range.start.row + index, col: reference.range.start.col }
          : { row: reference.range.start.row, col: reference.range.start.col + index };
        expect(await runtime.execute({kind: "cells.write", sheetId: dataSheetId, writes: [{...cell, input: input!}]})).toMatchObject({status: "committed"});
      }
    }
    for (const [index, input] of ["Seeded Bubble", "X axis", "Y axis"].entries()) {
      const {cell} = labelSource(index);
      expect(await runtime.execute({kind: "cells.write", sheetId: dataSheetId, writes: [{...cell, input}]})).toMatchObject({status: "committed"});
    }
    expect(await runtime.execute({kind: "chart.create", definition: {sheetId: chartSheetId, name: "Chart 1", zIndex: 0,
      anchor: {cell: {row: 1, col: 1}, offsetX: 0, offsetY: 0, width: 420, height: 260}, chart,
    }})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "sheet.spliceAxis", sheetId: dataSheetId, axis, operation: "insert", index: start - 1, count: 1})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "sheet.rename", sheetId: dataSheetId, name: `Data ${seed.toString(16)}`})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "sheet.moveBefore", sheetId: dataSheetId, beforeSheetId: chartSheetId})).toMatchObject({status: "committed"});
    const transformed = runtime.snapshot().document().sheetObjects["object-1"]?.chart;
    if (!transformed?.series?.[0]) throw new Error(`Expected transformed XLSX chart refs for seed ${seed}.`);
    // Every authored reference lies after the inserted axis position.
    const coordinateKey = axis === "row" ? "row" : "col";
    const shiftedChart = JSON.parse(JSON.stringify(chart, (key, value) => key === coordinateKey ? value + 1 : value));
    expect(transformed).toMatchObject(shiftedChart);
    return {chartSheetId, dataSheetId, runtime, transformed};
  } catch (error) {runtime.dispose(); throw error;}
}

function rangeOnImportedSheet(
  reference: ChartRangeReference | undefined,
  expected: {readonly range?: ChartRangeReference["range"]},
  importedSheetId: string,
) {
  expect(expected.range).toBeDefined();
  expect(reference).toEqual({
    range: expected.range,
    sheetId: importedSheetId,
  });
}

function cellOnImportedSheet(
  reference: ChartCellReference | undefined,
  expected: ChartCellReference,
  importedSheetId: string,
) {
  expect(reference).toEqual({
    cell: expected.cell,
    sheetId: importedSheetId,
  });
}

describe("XLSX structural chart-reference compatibility", () => {
  it.each(STRUCTURAL_SEEDS)(
    "seed %# preserves supported transformed refs and warns for omitted Bubble categories",
    async (seed) => {
      const {chartSheetId, runtime, transformed} = await createTransformedWorkbook(seed);
      try {
        const before = runtime.snapshot(), document = before.document();
        const chartSheetName = document.sheets[chartSheetId]?.name;
        const dataSheetName = `Data ${seed.toString(16)}`;
        const exported = await serializeRuntimeXlsxWorkbook(document);
        const imported = await parseXlsxWorkbook(exported.bytes);
        const importedDataSheetId = imported.state.sheetOrder.find((sheetId) => (
          imported.state.sheets[sheetId]?.name === dataSheetName
        ));
        const importedChartObject = Object.values(imported.state.sheetObjects ?? {})
          .find((object) => object.kind === "chart");
        if (!importedChartObject || importedChartObject.kind !== "chart") {
          throw new Error(`Expected imported XLSX chart for seed ${seed}.`);
        }
        const importedChart = importedChartObject.chart;
        const expectedSeries = transformed.series![0]!;

        expect(exported.warnings).toEqual([{
          code: "charts",
          message: BUBBLE_CATEGORY_WARNING,
          sheetName: chartSheetName,
        }]);
        expect(imported.warnings).toEqual([]);
        expect(importedDataSheetId).toBeDefined();
        expect(imported.state.sheetOrder[0]).toBe(importedDataSheetId);
        expect(imported.state.sheetOrder.map((sheetId) => imported.state.sheets[sheetId]?.name))
          .toEqual([dataSheetName, chartSheetName]);
        expect(imported.state.sheets[importedChartObject.sheetId]?.name).toBe(chartSheetName);
        expect(importedChartObject.sheetId).not.toBe(importedDataSheetId);
        expect(importedChart?.type).toBe("bubble");
        expect(importedChart?.categorySource).toBeUndefined();
        rangeOnImportedSheet(
          importedChart?.series?.[0]?.xValuesSource,
          expectedSeries.xValuesSource!,
          importedDataSheetId!,
        );
        rangeOnImportedSheet(
          importedChart?.series?.[0]?.valuesSource,
          expectedSeries.valuesSource!,
          importedDataSheetId!,
        );
        rangeOnImportedSheet(
          importedChart?.series?.[0]?.bubbleSizeSource,
          expectedSeries.bubbleSizeSource!,
          importedDataSheetId!,
        );
        cellOnImportedSheet(
          importedChart?.series?.[0]?.nameSource,
          expectedSeries.nameSource!,
          importedDataSheetId!,
        );
        cellOnImportedSheet(
          importedChart?.titleOptions?.source,
          transformed.titleOptions!.source!,
          importedDataSheetId!,
        );
        cellOnImportedSheet(
          importedChart?.axes?.primaryCategory?.title?.source,
          transformed.axes!.primaryCategory!.title!.source!,
          importedDataSheetId!,
        );
        cellOnImportedSheet(
          importedChart?.axes?.primaryValue?.title?.source,
          transformed.axes!.primaryValue!.title!.source!,
          importedDataSheetId!,
        );
        const current = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {time: 1000, randomSeed: 42});
        expect(current.warnings).toEqual([]);
        const loaded = loadWorkbookRuntime(current.document, {}, error => {throw error;});
        expect(loaded.status).toBe("loaded");
        if (loaded.status !== "loaded") throw Error(loaded.message);
        try {
          const objectId = Object.keys(current.document.sheetObjects)[0];
          const data = loaded.runtime.snapshot().chartData(objectId);
          expect(data).not.toBeNull();
          expect(data?.series).toHaveLength(1);
          expect(data?.series[0].points.map(point => point.x?.numericValue)).toEqual([1, 2, 3]);
          expect(data?.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20, 30]);
          expect(data?.series[0].points.map(point => point.bubbleSize?.numericValue)).toEqual([100, 200, 300]);
          expect(loaded.runtime.snapshot().document()).toEqual(current.document);
        } finally {loaded.runtime.dispose();}
        expect(runtime.snapshot()).toBe(before);
        expect(runtime.snapshot().document()).toEqual(document);
      } finally {runtime.dispose();}
    },
  );
});
