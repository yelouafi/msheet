import { describe, expect, it, vi } from "vitest";
import type { CellRange } from "@msheet/core/types";
import {
  createObjectStructuralIntegrityFixture,
  takeObjectStructuralDurableIdentity,
  takeObjectStructuralIntegritySnapshot,
  type ObjectStructuralIntegrityFixture,
} from "./helpers/workbook-object-structural-integrity";

type Axis = "row" | "column";

function chartSemantics(
  data: ReturnType<typeof takeObjectStructuralIntegritySnapshot>["chartData"],
) {
  return data
    ? {
        categories: data.categories,
        series: data.series.map((series) => ({
          name: series.name,
          pointIndexes: series.pointIndexes,
          semanticKey: series.semanticKey,
          sourceIndex: series.sourceIndex,
          values: series.values,
        })),
      }
    : null;
}

function shiftedRange(
  range: CellRange | undefined,
  axis: Axis,
  amount: number,
): CellRange {
  if (!range) throw Error("Expected authored chart range");
  return {
    start: {
      row: range.start.row + (axis === "row" ? amount : 0),
      col: range.start.col + (axis === "column" ? amount : 0),
    },
    end: {
      row: range.end.row + (axis === "row" ? amount : 0),
      col: range.end.col + (axis === "column" ? amount : 0),
    },
    ...(range.sheet ? { sheet: range.sheet } : {}),
  };
}

vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
async function selectWholeAxis(f: ObjectStructuralIntegrityFixture,sheetId:string,axis:Axis,index:number) {await f.session.selectHeader(sheetId,{kind:axis,index});}
const splice=(f:ObjectStructuralIntegrityFixture,axis:Axis,operation:"insertBefore"|"delete")=>f.session.execute({kind:"session.spliceSelection",axis,operation});
function expectSourceReferencesShifted(
  before: ReturnType<typeof takeObjectStructuralIntegritySnapshot>,
  after: ReturnType<typeof takeObjectStructuralIntegritySnapshot>,
  axis: Axis,
): void {
  expect(after.table.range).toEqual(shiftedRange(before.table.range, axis, 1));
  expect(after.worksheetFilter?.range).toEqual(
    shiftedRange(before.worksheetFilter!.range, axis, 1),
  );
  expect(after.pivotSource.range).toEqual(
    shiftedRange(before.pivotSource.range, axis, 1),
  );

  const beforeChart = before.chart;
  const afterChart = after.chart;
  if (
    !beforeChart
    || beforeChart.kind !== "chart"
    || !afterChart
    || afterChart.kind !== "chart"
    || beforeChart.chart?.source?.kind !== "range"
    || afterChart.chart?.source?.kind !== "range"
  ) {
    throw new Error("Expected range-backed chart snapshots.");
  }
  expect(afterChart.chart.source.range).toEqual(
    shiftedRange(beforeChart.chart.source.range, axis, 1),
  );
  expect(afterChart.chart.categorySource?.range).toEqual(
    shiftedRange(beforeChart.chart.categorySource!.range, axis, 1),
  );
  expect(afterChart.chart.series?.flatMap((series) => (
    series.valuesSource ? [series.valuesSource.range] : []
  ))).toEqual(beforeChart.chart.series?.flatMap((series) => (
    series.valuesSource ? [shiftedRange(series.valuesSource.range, axis, 1)] : []
  )));
  expect(afterChart.chart.series?.flatMap((series) => (
    series.nameSource ? [series.nameSource.cell] : []
  ))).toEqual(beforeChart.chart.series?.flatMap((series) => (
    series.nameSource
      ? [{
          row: series.nameSource.cell.row + (axis === "row" ? 1 : 0),
          col: series.nameSource.cell.col + (axis === "column" ? 1 : 0),
        }]
      : []
  )));
  expect(afterChart.chart.titleOptions?.source?.cell).toEqual({
    row: beforeChart.chart.titleOptions!.source!.cell.row + (axis === "row" ? 1 : 0),
    col: beforeChart.chart.titleOptions!.source!.cell.col + (axis === "column" ? 1 : 0),
  });
  expect(afterChart.chart.axes?.primaryValue?.title?.source?.cell).toEqual({
    row: beforeChart.chart.axes!.primaryValue!.title!.source!.cell.row
      + (axis === "row" ? 1 : 0),
    col: beforeChart.chart.axes!.primaryValue!.title!.source!.cell.col
      + (axis === "column" ? 1 : 0),
  });

  const beforeTableCriterion = before.table.filter?.criteria[2];
  const beforeRangeCriterion = before.worksheetFilter?.criteria[6];
  const tableCriterionCol = axis === "column" ? 3 : 2;
  const rangeCriterionCol = axis === "column" ? 7 : 6;
  expect(after.table.filter?.criteria).toEqual({
    [tableCriterionCol]: beforeTableCriterion,
  });
  expect(after.worksheetFilter?.criteria).toEqual({
    [rangeCriterionCol]: beforeRangeCriterion,
  });
  expect(after.filteredRows).toEqual(axis === "row"
    ? Object.fromEntries(Object.keys(before.filteredRows).map((row) => [
        Number(row) + 1,
        true,
      ]))
    : before.filteredRows);
}

function expectReportAnchorsShifted(
  before: ReturnType<typeof takeObjectStructuralIntegritySnapshot>,
  after: ReturnType<typeof takeObjectStructuralIntegritySnapshot>,
  axis: Axis,
): void {
  expect(after.pivotTable.anchor).toEqual({
    row: before.pivotTable.anchor.row + (axis === "row" ? 1 : 0),
    col: before.pivotTable.anchor.col + (axis === "column" ? 1 : 0),
  });
  for (const key of ["chart", "pivotChart", "slicer"] as const) {
    const beforeObject = before[key];
    const afterObject = after[key];
    if (!beforeObject || !afterObject) throw new Error(`Expected ${key}.`);
    expect(afterObject.anchor).toEqual({
      ...beforeObject.anchor,
      cell: {
        row: beforeObject.anchor.cell.row + (axis === "row" ? 1 : 0),
        col: beforeObject.anchor.cell.col + (axis === "column" ? 1 : 0),
      },
    });
  }
}

describe("object-level structural integrity", () => {
  it.each(["row", "column"] as const)(
    "preserves identities and source references through %s insert/delete history",
    async (axis) => {
      const fixture = await createObjectStructuralIntegrityFixture();
      try {
      const before = takeObjectStructuralIntegritySnapshot(fixture);
      const beforeDocument = fixture.session.snapshot().workbook.document();
      const durableIdentity = takeObjectStructuralDurableIdentity(fixture);

      await selectWholeAxis(fixture, fixture.sourceSheetId, axis, 1);
      expect(await splice(fixture, axis, "insertBefore")).toMatchObject({status:"committed"});
      const inserted = takeObjectStructuralIntegritySnapshot(fixture);
      const insertedDocument = fixture.session.snapshot().workbook.document();
      expect(takeObjectStructuralDurableIdentity(fixture)).toEqual(durableIdentity);
      expectSourceReferencesShifted(before, inserted, axis);
      expect(chartSemantics(inserted.chartData)).toEqual(chartSemantics(before.chartData));
      expect(chartSemantics(inserted.pivotChartData))
        .toEqual(chartSemantics(before.pivotChartData));
      expect(inserted.pivotTable).toEqual(before.pivotTable);
      expect(inserted.chart?.anchor).toEqual(before.chart?.anchor);
      expect(inserted.pivotChart?.anchor).toEqual(before.pivotChart?.anchor);
      expect(inserted.slicer?.anchor).toEqual(before.slicer?.anchor);

      await fixture.session.undo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
      expect(fixture.session.snapshot().workbook.document()).toEqual(beforeDocument);
      await fixture.session.redo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(inserted);
      expect(fixture.session.snapshot().workbook.document()).toEqual(insertedDocument);

      await selectWholeAxis(fixture, fixture.sourceSheetId, axis, 1);
      expect(await splice(fixture, axis, "delete")).toMatchObject({status:"committed"});
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
      const deletedDocument = fixture.session.snapshot().workbook.document();
      await fixture.session.undo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(inserted);
      expect(fixture.session.snapshot().workbook.document()).toEqual(insertedDocument);
      await fixture.session.redo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
      expect(fixture.session.snapshot().workbook.document()).toEqual(deletedDocument);
      } finally {fixture.session.dispose();}
    },
  );

  it.each(["row", "column"] as const)(
    "preserves identities and report anchors through %s insert/delete history",
    async (axis) => {
      const fixture = await createObjectStructuralIntegrityFixture();
      try {
      const before = takeObjectStructuralIntegritySnapshot(fixture);
      const beforeDocument = fixture.session.snapshot().workbook.document();
      const durableIdentity = takeObjectStructuralDurableIdentity(fixture);

      await selectWholeAxis(fixture, fixture.reportSheetId, axis, 1);
      expect(await splice(fixture, axis, "insertBefore")).toMatchObject({status:"committed"});
      const inserted = takeObjectStructuralIntegritySnapshot(fixture);
      const insertedDocument = fixture.session.snapshot().workbook.document();
      expect(takeObjectStructuralDurableIdentity(fixture)).toEqual(durableIdentity);
      expectReportAnchorsShifted(before, inserted, axis);
      expect(inserted.table).toEqual(before.table);
      expect(inserted.worksheetFilter).toEqual(before.worksheetFilter);
      expect(inserted.pivotSource).toEqual(before.pivotSource);
      expect(chartSemantics(inserted.chartData)).toEqual(chartSemantics(before.chartData));
      expect(chartSemantics(inserted.pivotChartData))
        .toEqual(chartSemantics(before.pivotChartData));

      await fixture.session.undo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
      expect(fixture.session.snapshot().workbook.document()).toEqual(beforeDocument);
      await fixture.session.redo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(inserted);
      expect(fixture.session.snapshot().workbook.document()).toEqual(insertedDocument);

      await selectWholeAxis(fixture, fixture.reportSheetId, axis, 1);
      expect(await splice(fixture, axis, "delete")).toMatchObject({status:"committed"});
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
      const deletedDocument = fixture.session.snapshot().workbook.document();
      await fixture.session.undo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(inserted);
      expect(fixture.session.snapshot().workbook.document()).toEqual(insertedDocument);
      await fixture.session.redo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
      expect(fixture.session.snapshot().workbook.document()).toEqual(deletedDocument);
      } finally {fixture.session.dispose();}
    },
  );

});
