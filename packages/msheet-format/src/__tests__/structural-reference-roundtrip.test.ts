import { describe, expect, it } from "vitest";
import type { ChartRangeReference, ChartSheetObjectSpec } from "@msheet/core/types";
import { SpreadsheetEngine } from "@msheet/workbook";
import { parseNativeWorkbook, serializeNativeWorkbook } from "../index";

const STRUCTURAL_SEEDS = [0x1a2b3c4d, 0x8badf00d] as const;

function createRandom(seed: number): () => number {
  let state = seed >>> 0;
  return () => {
    state = (Math.imul(state, 1_664_525) + 1_013_904_223) >>> 0;
    return state / 0x1_0000_0000;
  };
}

function createTransformedWorkbook(seed: number) {
  const random = createRandom(seed);
  const axis = random() < 0.5 ? "row" as const : "column" as const;
  const start = 3 + Math.floor(random() * 3);
  const engine = new SpreadsheetEngine({ cols: 14, persistence: null, rows: 18 });
  const chartSheetId = engine.getState().sheetOrder[0]!;
  const dataSheetId = engine.addSheet();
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
      engine.setCellInput(dataSheetId, cell.row, cell.col, input!);
    }
  }
  ["Seeded Bubble", "X axis", "Y axis"].forEach((input, index) => {
    const cell = labelCell(index);
    engine.setCellInput(dataSheetId, cell.row, cell.col, input);
  });
  const object = engine.createChartSheetObject(chartSheetId, {
    anchor: { cell: { row: 1, col: 1 } },
    chart,
  });
  if (!object) throw new Error(`Expected native chart fixture for seed ${seed}.`);

  expect(axis === "row"
    ? engine.insertRows(dataSheetId, start - 1)
    : engine.insertColumns(dataSheetId, start - 1)).toBe(true);
  expect(engine.renameSheet(dataSheetId, `Data ${seed.toString(16)}`)).toBe(true);
  expect(engine.moveSheet(dataSheetId, 0)).toBe(true);
  return { dataSheetId, engine, objectId: object.id };
}

describe("native structural chart-reference compatibility", () => {
  it.each(STRUCTURAL_SEEDS)(
    "seed %# preserves every transformed reference exactly",
    (seed) => {
      const { dataSheetId, engine, objectId } = createTransformedWorkbook(seed);
      const state = engine.createPersistedState();
      const parsed = parseNativeWorkbook(serializeNativeWorkbook(state));

      expect(parsed.migratedFromVersion).toBeNull();
      expect(parsed.state).toEqual(state);
      expect(parsed.state.sheetOrder[0]).toBe(dataSheetId);
      expect(parsed.state.sheets[dataSheetId]?.name).toBe(`Data ${seed.toString(16)}`);
      expect(parsed.state.sheetObjects?.[objectId]?.chart)
        .toEqual(state.sheetObjects?.[objectId]?.chart);
    },
  );
});
