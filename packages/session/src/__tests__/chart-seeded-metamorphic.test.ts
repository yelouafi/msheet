import { createChartRenderViewModel } from "@msheet/charts";
import type { ChartRangeReference } from "@msheet/core/types";
import { SpreadsheetEngine } from "@msheet/workbook";
import { describe, expect, it } from "vitest";

const CASE_SEEDS = [
  0x1020_3040,
  0x3141_5926,
  0x5eed_c0de,
  0x7f4a_7c15,
  0x9e37_79b9,
  0xc001_d00d,
] as const;

class SeededCase {
  private state: number;

  constructor(readonly seed: number) {
    this.state = seed >>> 0;
  }

  boolean(probability = 0.5): boolean {
    return this.next() < probability;
  }

  integer(min: number, max: number): number {
    return min + Math.floor(this.next() * (max - min + 1));
  }

  pick<T>(values: readonly T[]): T {
    return values[this.integer(0, values.length - 1)]!;
  }

  subset(length: number, probability = 0.35): number[] {
    return Array.from({ length }, (_, index) => index)
      .filter(() => this.boolean(probability));
  }

  private next(): number {
    // Numerical Recipes LCG. Integer overflow is intentional and reproducible.
    this.state = (Math.imul(this.state, 1_664_525) + 1_013_904_223) >>> 0;
    return this.state / 0x1_0000_0000;
  }
}

function seededTest(
  title: string,
  run: (generated: SeededCase) => void,
): void {
  describe(title, () => {
    for (const seed of CASE_SEEDS) {
      it(`seed=0x${seed.toString(16).padStart(8, "0")}`, () => {
        run(new SeededCase(seed));
      });
    }
  });
}

function range(
  sheetId: string,
  startRow: number,
  endRow: number,
  col: number,
): ChartRangeReference {
  return {
    range: {
      start: { row: startRow, col },
      end: { row: endRow, col },
    },
    sheetId,
  };
}

function setNumberColumn(
  engine: SpreadsheetEngine,
  sheetId: string,
  startRow: number,
  col: number,
  values: readonly number[],
): void {
  values.forEach((value, index) => {
    engine.setCellInput(sheetId, startRow + index, col, String(value));
  });
}

seededTest("seeded Scatter visibility projection is local and reversible", (generated) => {
  const pointCount = generated.integer(3, 7);
  const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 40 });
  const chartSheetId = engine.getState().sheetOrder[0]!;
  const firstRoleSheetId = engine.addSheet();
  const secondRoleSheetId = engine.addSheet();

  engine.setCellInput(chartSheetId, 0, 0, "Category");
  engine.setCellInput(chartSheetId, 0, 1, "Base");
  for (let index = 0; index < pointCount; index += 1) {
    engine.setCellInput(chartSheetId, index + 1, 0, `P${index + 1}`);
    engine.setCellInput(chartSheetId, index + 1, 1, String(index + 1));
  }

  const roleFixtures = [firstRoleSheetId, secondRoleSheetId].map((sheetId, seriesIndex) => {
    const yStart = generated.integer(0, 2);
    const xStart = pointCount + generated.integer(4, 7);
    const yValues = Array.from({ length: pointCount }, (_, index) => (
      (seriesIndex + 1) * 1_000 + generated.integer(1, 50) + index * 10
    ));
    const xValues = Array.from({ length: pointCount }, (_, index) => (
      (seriesIndex + 1) * 100 + generated.integer(1, 9) + index
    ));
    setNumberColumn(engine, sheetId, yStart, 0, yValues);
    setNumberColumn(engine, sheetId, xStart, 1, xValues);
    return { sheetId, xStart, xValues, yStart, yValues };
  });

  const object = engine.createChartSheetObject(chartSheetId, {
    anchor: { cell: { row: 0, col: 4 } },
    chart: {
      dataOptions: { includeHiddenRows: false },
      series: roleFixtures.map((fixture, index) => ({
        name: `Series ${index + 1}`,
        valuesSource: range(
          fixture.sheetId,
          fixture.yStart,
          fixture.yStart + pointCount - 1,
          0,
        ),
        xValuesSource: range(
          fixture.sheetId,
          fixture.xStart,
          fixture.xStart + pointCount - 1,
          1,
        ),
      })),
      source: {
        kind: "range",
        orientation: "columns",
        range: { start: { row: 0, col: 0 }, end: { row: pointCount, col: 1 } },
        sheetId: chartSheetId,
      },
      type: "scatter",
    },
  });
  if (!object) throw new Error("Expected seeded Scatter chart");

  const baselineObject = engine.getSheetObject(object.id);
  const baselineData = engine.getResolvedChartData(object.id);
  const hiddenBySeries = roleFixtures.map((fixture) => {
    const hiddenYIndexes = generated.subset(pointCount);
    const hiddenXIndexes = generated.subset(pointCount);
    hiddenYIndexes.forEach((index) => {
      expect(engine.hideRows(fixture.sheetId, fixture.yStart + index)).toBe(true);
    });
    hiddenXIndexes.forEach((index) => {
      expect(engine.hideRows(fixture.sheetId, fixture.xStart + index)).toBe(true);
    });
    return { hiddenXIndexes, hiddenYIndexes };
  });

  const projected = engine.getResolvedChartData(object.id);
  expect(projected?.categories).toEqual(
    Array.from({ length: pointCount }, (_, index) => `P${index + 1}`),
  );
  roleFixtures.forEach((fixture, seriesIndex) => {
    const hidden = new Set([
      ...hiddenBySeries[seriesIndex]!.hiddenXIndexes,
      ...hiddenBySeries[seriesIndex]!.hiddenYIndexes,
    ]);
    const retainedIndexes = Array.from({ length: pointCount }, (_, index) => index)
      .filter((index) => !hidden.has(index));
    const series = projected?.series.find((candidate) => (
      candidate.presentationIndex === seriesIndex
    ));
    expect(series, `missing projected series ${seriesIndex}`).toMatchObject({
      name: `Series ${seriesIndex + 1}`,
      pointIndexes: retainedIndexes,
      values: retainedIndexes.map((index) => fixture.yValues[index]),
      xValues: retainedIndexes.map((index) => fixture.xValues[index]),
    });
  });

  roleFixtures.forEach((fixture, seriesIndex) => {
    hiddenBySeries[seriesIndex]!.hiddenYIndexes.forEach((index) => {
      expect(engine.showRows(fixture.sheetId, fixture.yStart + index)).toBe(true);
    });
    hiddenBySeries[seriesIndex]!.hiddenXIndexes.forEach((index) => {
      expect(engine.showRows(fixture.sheetId, fixture.xStart + index)).toBe(true);
    });
  });
  expect(engine.getResolvedChartData(object.id)).toEqual(baselineData);
  expect(engine.getSheetObject(object.id)).toEqual(baselineObject);
});

seededTest("seeded Scatter role cardinality never fabricates explicit X", (generated) => {
  const categoryCount = generated.integer(2, 6);
  const yCount = generated.integer(1, 8);
  const xCount = generated.integer(1, 8);
  const hasExplicitX = generated.boolean(0.8);
  const blankXIndex = hasExplicitX && xCount > 1
    ? generated.integer(0, xCount - 1)
    : -1;
  const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 24 });
  const chartSheetId = engine.getState().sheetOrder[0]!;
  const roleSheetId = engine.addSheet();

  engine.setCellInput(chartSheetId, 0, 0, "Category");
  engine.setCellInput(chartSheetId, 0, 1, "Base");
  for (let index = 0; index < categoryCount; index += 1) {
    engine.setCellInput(chartSheetId, index + 1, 0, `C${index + 1}`);
    engine.setCellInput(chartSheetId, index + 1, 1, String(index + 1));
  }
  const yValues = Array.from({ length: yCount }, (_, index) => 10 + index * 10);
  const xValues = Array.from({ length: xCount }, (_, index) => 100 + index * 5);
  setNumberColumn(engine, roleSheetId, 0, 0, yValues);
  xValues.forEach((value, index) => {
    if (index !== blankXIndex) {
      engine.setCellInput(roleSheetId, 10 + index, 1, String(value));
    }
  });

  const object = engine.createChartSheetObject(chartSheetId, {
    anchor: { cell: { row: 0, col: 4 } },
    chart: {
      series: [{
        name: "Generated",
        valuesSource: range(roleSheetId, 0, yCount - 1, 0),
        ...(hasExplicitX
          ? { xValuesSource: range(roleSheetId, 10, 10 + xCount - 1, 1) }
          : {}),
      }],
      source: {
        kind: "range",
        orientation: "columns",
        range: {
          start: { row: 0, col: 0 },
          end: { row: categoryCount, col: 1 },
        },
        sheetId: chartSheetId,
      },
      type: "scatter",
    },
  });
  if (!object) throw new Error("Expected seeded Scatter chart");
  const data = engine.getResolvedChartData(object.id);
  if (!data) throw new Error("Expected seeded Scatter data");
  const model = createChartRenderViewModel({
    chart: object.chart,
    data,
    fallbackTitle: "Generated Scatter",
  });
  if (model.kind !== "scatter") throw new Error("Expected Scatter render model");

  // Explicit Scatter roles intersect by logical position. Orphan X or Y
  // values do not create points; extra source categories remain visible gaps.
  const alignedRoleCount = hasExplicitX ? Math.min(xCount, yCount) : yCount;
  const pointCount = Math.max(categoryCount, alignedRoleCount);
  expect(model.scatterSeries[0]?.points).toHaveLength(pointCount);
  model.scatterSeries[0]?.points.forEach((point, index) => {
    const expectedX = index >= alignedRoleCount
      ? null
      : hasExplicitX
        ? index < xCount && index !== blankXIndex
          ? xValues[index]!
          : null
        : index + 1;
    const expectedY = expectedX !== null && index < yCount
      ? yValues[index]!
      : null;
    expect(point, `point ${index}`).toMatchObject({
      value: expectedY,
      xValue: expectedX,
    });
    expect(point.xLabel).toBe(
      expectedX === null ? "" : String(expectedX),
    );
  });
});
