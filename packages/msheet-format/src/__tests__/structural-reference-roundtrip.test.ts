import { describe, expect, it, vi } from "vitest";
import type { ChartRangeReference, ChartSheetObjectSpec } from "@msheet/core/types";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});

const STRUCTURAL_SEEDS = [0x1a2b3c4d, 0x8badf00d] as const;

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
  const labelCell = (offset: number) => axis === "row"
    ? { row: start + offset, col: 9 }
    : { row: 9, col: start + offset };
  const [categorySource, xValuesSource, valuesSource, bubbleSizeSource] = [
    range(1),
    range(2),
    range(3),
    range(4),
  ];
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
    const cell = labelCell(index);
    expect(await runtime.execute({kind: "cells.write", sheetId: dataSheetId, writes: [{...cell, input}]})).toMatchObject({status: "committed"});
  }
  expect(await runtime.execute({kind: "chart.create", definition: {sheetId: chartSheetId, name: "Chart 1", zIndex: 0,
    anchor: {cell: {row: 1, col: 1}, offsetX: 0, offsetY: 0, width: 420, height: 260}, chart,
  }})).toMatchObject({status: "committed"});
  expect(await runtime.execute({kind: "sheet.spliceAxis", sheetId: dataSheetId, axis, operation: "insert", index: start - 1, count: 1})).toMatchObject({status: "committed"});
  expect(await runtime.execute({kind: "sheet.rename", sheetId: dataSheetId, name: "Data " + seed.toString(16)})).toMatchObject({status: "committed"});
  expect(await runtime.execute({kind: "sheet.moveBefore", sheetId: dataSheetId, beforeSheetId: chartSheetId})).toMatchObject({status: "committed"});
  return {dataSheetId, runtime, objectId: "object-1"};
  } catch (error) {runtime.dispose(); throw error;}
}

describe("native structural chart-reference compatibility", () => {
  it.each(STRUCTURAL_SEEDS)(
    "seed %# preserves every transformed reference exactly",
    async (seed) => {
      const {dataSheetId, runtime, objectId} = await createTransformedWorkbook(seed);
      try {
        const state = runtime.snapshot().document(), data = runtime.snapshot().chartData(objectId);
        const adapter = new RuntimeMsheetFormatAdapter({});
        const exported = await adapter.export(state), parsed = await adapter.import(exported.bytes);
        expect(exported.diagnostics).toEqual([]); expect(parsed.diagnostics).toEqual([]);
        expect(parsed.document).toEqual(state);
        expect(parsed.document.sheetOrder[0]).toBe(dataSheetId);
        expect(parsed.document.sheets[dataSheetId]?.name).toBe("Data " + seed.toString(16));
        expect(parsed.document.sheetObjects[objectId]?.chart).toEqual(state.sheetObjects[objectId]?.chart);
        const loaded = loadWorkbookRuntime(parsed.document, {}, error => {throw error;});
        expect(loaded.status).toBe("loaded");
        if (loaded.status !== "loaded") throw Error(loaded.message);
        try {expect(loaded.runtime.snapshot().chartData(objectId)).toEqual(data);}
        finally {loaded.runtime.dispose();}
        expect(runtime.snapshot().document()).toEqual(state);
      } finally {runtime.dispose();}
    },
  );
});
