import { createChartPointRenderViewModel } from "@msheet/charts";
import type { ChartRangeReference } from "@msheet/core/types";
import {createWorkbookSession, type WorkbookSession} from "../runtime";
import { describe, expect, it, vi } from "vitest";

vi.mock("@msheet/workbook", () => {throw new Error("Seeded charts must use the current workbook.");});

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
  run: (generated: SeededCase) => Promise<void>,
): void {
  describe(title, () => {
    for (const seed of CASE_SEEDS) {
      it(`seed=0x${seed.toString(16).padStart(8, "0")}`, async () => {
        await run(new SeededCase(seed));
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

async function write(session: WorkbookSession, sheetId: string, row: number, col: number, input: string) {
  expect(await session.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]})).toMatchObject({status: "committed"});
}
async function setNumberColumn(session: WorkbookSession, sheetId: string, startRow: number, col: number, values: readonly number[]) {
  for (const [index, value] of values.entries()) await write(session, sheetId, startRow + index, col, String(value));
}
async function setRowHidden(session: WorkbookSession, sheetId: string, index: number, hidden: boolean) {
  expect(await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index, hidden}]})).toMatchObject({status: "committed"});
}

seededTest("seeded Scatter visibility projection is local and reversible", async generated => {
  const pointCount = generated.integer(3, 7);
  const session = createWorkbookSession({cols: 10, rows: 40}, error => {throw error;});
  try {
    const chartSheetId = "sheet-1";
    expect(await session.createSheet("First roles")).toMatchObject({status: "committed"});
    expect(await session.createSheet("Second roles")).toMatchObject({status: "committed"});
    await write(session, chartSheetId, 0, 0, "Category");
    await write(session, chartSheetId, 0, 1, "Base");
    for (let index = 0; index < pointCount; index++) {
      await write(session, chartSheetId, index + 1, 0, "P" + (index + 1));
      await write(session, chartSheetId, index + 1, 1, String(index + 1));
    }
    const roleFixtures = [];
    for (const [seriesIndex, sheetId] of ["sheet-2", "sheet-3"].entries()) {
      const yStart = generated.integer(0, 2);
      const xStart = pointCount + generated.integer(4, 7);
      const yValues = Array.from({length: pointCount}, (_, index) => (seriesIndex + 1) * 1_000 + generated.integer(1, 50) + index * 10);
      const xValues = Array.from({length: pointCount}, (_, index) => (seriesIndex + 1) * 100 + generated.integer(1, 9) + index);
      await setNumberColumn(session, sheetId, yStart, 0, yValues);
      await setNumberColumn(session, sheetId, xStart, 1, xValues);
      roleFixtures.push({sheetId, xStart, xValues, yStart, yValues});
    }
    expect(await session.execute({kind: "chart.create", definition: {
      sheetId: chartSheetId, name: "Generated Scatter", zIndex: 0,
      anchor: {cell: {row: 0, col: 4}, offsetX: 0, offsetY: 0, width: 420, height: 260},
      chart: {
        type: "scatter", dataOptions: {includeHiddenRows: false},
        series: roleFixtures.map((fixture, index) => ({
          name: "Series " + (index + 1),
          valuesSource: range(fixture.sheetId, fixture.yStart, fixture.yStart + pointCount - 1, 0),
          xValuesSource: range(fixture.sheetId, fixture.xStart, fixture.xStart + pointCount - 1, 1),
        })),
        source: {kind: "range", orientation: "columns", sheetId: chartSheetId,
          range: {start: {row: 0, col: 0}, end: {row: pointCount, col: 1}}},
      },
    }})).toMatchObject({status: "committed"});
    const baselineObject = session.snapshot().workbook.object("object-1");
    const baselineData = session.snapshot().workbook.chartData("object-1");
    const hiddenBySeries: {hiddenXIndexes: number[]; hiddenYIndexes: number[]}[] = [];
    for (const fixture of roleFixtures) {
      const hiddenYIndexes = generated.subset(pointCount);
      const hiddenXIndexes = generated.subset(pointCount);
      for (const index of hiddenYIndexes) await setRowHidden(session, fixture.sheetId, fixture.yStart + index, true);
      for (const index of hiddenXIndexes) await setRowHidden(session, fixture.sheetId, fixture.xStart + index, true);
      hiddenBySeries.push({hiddenXIndexes, hiddenYIndexes});
    }
    const projected = session.snapshot().workbook.chartData("object-1");
    expect(projected?.categories.map(category => category.text)).toEqual(Array.from({length: pointCount}, (_, index) => "P" + (index + 1)));
    roleFixtures.forEach((fixture, seriesIndex) => {
      const hidden = new Set([...hiddenBySeries[seriesIndex]!.hiddenXIndexes, ...hiddenBySeries[seriesIndex]!.hiddenYIndexes]);
      const retainedIndexes = Array.from({length: pointCount}, (_, index) => index).filter(index => !hidden.has(index));
      const series = projected?.series.find(candidate => candidate.presentationIndex === seriesIndex);
      expect(series, "missing projected series " + seriesIndex).toMatchObject({
        name: "Series " + (seriesIndex + 1),
        points: retainedIndexes.map(index => ({index, y: {numericValue: fixture.yValues[index]}, x: {numericValue: fixture.xValues[index]}})),
      });
    });
    for (const [seriesIndex, fixture] of roleFixtures.entries()) {
      for (const index of hiddenBySeries[seriesIndex]!.hiddenYIndexes) await setRowHidden(session, fixture.sheetId, fixture.yStart + index, false);
      for (const index of hiddenBySeries[seriesIndex]!.hiddenXIndexes) await setRowHidden(session, fixture.sheetId, fixture.xStart + index, false);
    }
    expect(session.snapshot().workbook.chartData("object-1")).toEqual(baselineData);
    expect(session.snapshot().workbook.object("object-1")).toEqual(baselineObject);
  } finally {session.dispose();}
});

seededTest("seeded Scatter role cardinality never fabricates explicit X", async generated => {
  const categoryCount = generated.integer(2, 6);
  const yCount = generated.integer(1, 8);
  const xCount = generated.integer(1, 8);
  const hasExplicitX = generated.boolean(0.8);
  const blankXIndex = hasExplicitX && xCount > 1 ? generated.integer(0, xCount - 1) : -1;
  const session = createWorkbookSession({cols: 8, rows: 24}, error => {throw error;});
  try {
    const chartSheetId = "sheet-1", roleSheetId = "sheet-2";
    expect(await session.createSheet("Roles")).toMatchObject({status: "committed"});
    await write(session, chartSheetId, 0, 0, "Category");
    await write(session, chartSheetId, 0, 1, "Base");
    for (let index = 0; index < categoryCount; index++) {
      await write(session, chartSheetId, index + 1, 0, "C" + (index + 1));
      await write(session, chartSheetId, index + 1, 1, String(index + 1));
    }
    const yValues = Array.from({length: yCount}, (_, index) => 10 + index * 10);
    const xValues = Array.from({length: xCount}, (_, index) => 100 + index * 5);
    await setNumberColumn(session, roleSheetId, 0, 0, yValues);
    for (const [index, value] of xValues.entries()) {
      if (index !== blankXIndex) await write(session, roleSheetId, 10 + index, 1, String(value));
    }
    expect(await session.execute({kind: "chart.create", definition: {
      sheetId: chartSheetId, name: "Generated Scatter", zIndex: 0,
      anchor: {cell: {row: 0, col: 4}, offsetX: 0, offsetY: 0, width: 420, height: 260},
      chart: {
        type: "scatter",
        series: [{name: "Generated", valuesSource: range(roleSheetId, 0, yCount - 1, 0),
          ...(hasExplicitX ? {xValuesSource: range(roleSheetId, 10, 10 + xCount - 1, 1)} : {})}],
        source: {kind: "range", orientation: "columns", sheetId: chartSheetId,
          range: {start: {row: 0, col: 0}, end: {row: categoryCount, col: 1}}},
      },
    }})).toMatchObject({status: "committed"});
    const object = session.snapshot().workbook.object("object-1");
    if (!object || object.kind !== "chart") throw new Error("Expected seeded Scatter chart");
    const data = session.snapshot().workbook.chartData(object.id);
    if (!data) throw new Error("Expected seeded Scatter data");
    const model = createChartPointRenderViewModel({chart: object.chart, data, fallbackTitle: "Generated Scatter"});
    if (model.kind !== "scatter") throw new Error("Expected Scatter render model");
    // Explicit roles intersect by logical position; unmatched categories retain gaps.
    const alignedRoleCount = hasExplicitX ? Math.min(xCount, yCount) : yCount;
    const pointCount = Math.max(categoryCount, alignedRoleCount);
    expect(model.scatterSeries[0]?.points).toHaveLength(pointCount);
    model.scatterSeries[0]?.points.forEach((point, index) => {
      const expectedX = index >= alignedRoleCount ? null : hasExplicitX
        ? index < xCount && index !== blankXIndex ? xValues[index]! : null : index + 1;
      const expectedY = expectedX !== null && index < yCount ? yValues[index]! : null;
      expect(point, "point " + index).toMatchObject({value: expectedY, xValue: expectedX});
      expect(point.xLabel).toBe(expectedX === null ? "" : String(expectedX));
    });
  } finally {session.dispose();}
});
