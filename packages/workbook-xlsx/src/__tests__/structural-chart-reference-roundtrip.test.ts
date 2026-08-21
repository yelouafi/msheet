import { describe, expect, it } from "vitest";
import type {
  ChartCellReference,
  ChartRangeReference,
  ChartSheetObjectSpec,
} from "@msheet/core/types";
import { SpreadsheetEngine } from "@msheet/workbook";
import { parseXlsxWorkbook, serializeXlsxWorkbook } from "../index";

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
      engine.setCellInput(dataSheetId, cell.row, cell.col, input!);
    }
  }
  ["Seeded Bubble", "X axis", "Y axis"].forEach((input, index) => {
    const { cell } = labelSource(index);
    engine.setCellInput(dataSheetId, cell.row, cell.col, input);
  });
  const object = engine.createChartSheetObject(chartSheetId, {
    anchor: { cell: { row: 1, col: 1 } },
    chart,
  });
  if (!object) throw new Error(`Expected XLSX chart fixture for seed ${seed}.`);

  expect(axis === "row"
    ? engine.insertRows(dataSheetId, start - 1)
    : engine.insertColumns(dataSheetId, start - 1)).toBe(true);
  expect(engine.renameSheet(dataSheetId, `Data ${seed.toString(16)}`)).toBe(true);
  expect(engine.moveSheet(dataSheetId, 0)).toBe(true);
  const transformed = engine.getSheetObject(object.id)?.chart;
  if (!transformed?.series?.[0]) {
    throw new Error(`Expected transformed XLSX chart refs for seed ${seed}.`);
  }
  return { chartSheetId, dataSheetId, engine, transformed };
}

function rangeOnImportedSheet(
  reference: ChartRangeReference | undefined,
  expected: ChartRangeReference,
  importedSheetId: string,
) {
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
      const { chartSheetId, engine, transformed } = createTransformedWorkbook(seed);
      const chartSheetName = engine.getSheet(chartSheetId)?.name;
      const dataSheetName = `Data ${seed.toString(16)}`;
      const exported = await serializeXlsxWorkbook(engine.createPersistedState());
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
    },
  );
});
