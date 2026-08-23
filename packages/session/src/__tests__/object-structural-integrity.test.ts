import { describe, expect, it } from "vitest";
import type { CellRange, SheetObject } from "@msheet/core/types";
import {
  createObjectStructuralIntegrityFixture,
  takeObjectStructuralDurableIdentity,
  takeObjectStructuralDurableReferences,
  takeObjectStructuralIntegritySnapshot,
  type ObjectStructuralIntegrityFixture,
} from "./helpers/object-structural-integrity";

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
  range: CellRange,
  axis: Axis,
  amount: number,
): CellRange {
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

function selectWholeAxis(
  fixture: ObjectStructuralIntegrityFixture,
  sheetId: string,
  axis: Axis,
  index: number,
): void {
  fixture.session.sheets.setActiveSheet(sheetId);
  fixture.session.selection.setRange(
    axis === "row" ? { row: index, col: 0 } : { row: 0, col: index },
    axis === "row" ? { row: index, col: 35 } : { row: 49, col: index },
  );
}

function insertSelectedAxis(
  fixture: ObjectStructuralIntegrityFixture,
  axis: Axis,
): boolean {
  return axis === "row"
    ? fixture.session.structural.insertRowsAbove()
    : fixture.session.structural.insertColumnsLeft();
}

function deleteSelectedAxis(
  fixture: ObjectStructuralIntegrityFixture,
  axis: Axis,
): boolean {
  return axis === "row"
    ? fixture.session.structural.deleteRows()
    : fixture.session.structural.deleteColumns();
}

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

function expectObjectAnchorMove(
  before: SheetObject,
  after: SheetObject,
  deltaX: number,
  deltaY: number,
): void {
  expect(after).toMatchObject({
    id: before.id,
    kind: before.kind,
    sheetId: before.sheetId,
    anchor: {
      ...before.anchor,
      offsetX: before.anchor.offsetX + deltaX,
      offsetY: before.anchor.offsetY + deltaY,
    },
  });
}

describe("object-level structural integrity", () => {
  it.each(["row", "column"] as const)(
    "preserves identities and source references through %s insert/delete history",
    (axis) => {
      const fixture = createObjectStructuralIntegrityFixture();
      const before = takeObjectStructuralIntegritySnapshot(fixture);
      const durableIdentity = takeObjectStructuralDurableIdentity(fixture);

      selectWholeAxis(fixture, fixture.sourceSheetId, axis, 1);
      expect(insertSelectedAxis(fixture, axis)).toBe(true);
      const inserted = takeObjectStructuralIntegritySnapshot(fixture);
      expect(takeObjectStructuralDurableIdentity(fixture)).toEqual(durableIdentity);
      expectSourceReferencesShifted(before, inserted, axis);
      expect(chartSemantics(inserted.chartData)).toEqual(chartSemantics(before.chartData));
      expect(chartSemantics(inserted.pivotChartData))
        .toEqual(chartSemantics(before.pivotChartData));
      expect(inserted.pivotTable).toEqual(before.pivotTable);
      expect(inserted.chart?.anchor).toEqual(before.chart?.anchor);
      expect(inserted.pivotChart?.anchor).toEqual(before.pivotChart?.anchor);
      expect(inserted.slicer?.anchor).toEqual(before.slicer?.anchor);

      fixture.session.undo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
      fixture.session.redo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(inserted);

      selectWholeAxis(fixture, fixture.sourceSheetId, axis, 1);
      expect(deleteSelectedAxis(fixture, axis)).toBe(true);
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
      fixture.session.undo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(inserted);
      fixture.session.redo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
    },
  );

  it.each(["row", "column"] as const)(
    "preserves identities and report anchors through %s insert/delete history",
    (axis) => {
      const fixture = createObjectStructuralIntegrityFixture();
      const before = takeObjectStructuralIntegritySnapshot(fixture);
      const durableIdentity = takeObjectStructuralDurableIdentity(fixture);

      selectWholeAxis(fixture, fixture.reportSheetId, axis, 1);
      expect(insertSelectedAxis(fixture, axis)).toBe(true);
      const inserted = takeObjectStructuralIntegritySnapshot(fixture);
      expect(takeObjectStructuralDurableIdentity(fixture)).toEqual(durableIdentity);
      expectReportAnchorsShifted(before, inserted, axis);
      expect(inserted.table).toEqual(before.table);
      expect(inserted.worksheetFilter).toEqual(before.worksheetFilter);
      expect(inserted.pivotSource).toEqual(before.pivotSource);
      expect(chartSemantics(inserted.chartData)).toEqual(chartSemantics(before.chartData));
      expect(chartSemantics(inserted.pivotChartData))
        .toEqual(chartSemantics(before.pivotChartData));

      fixture.session.undo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
      fixture.session.redo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(inserted);

      selectWholeAxis(fixture, fixture.reportSheetId, axis, 1);
      expect(deleteSelectedAxis(fixture, axis)).toBe(true);
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
      fixture.session.undo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(inserted);
      fixture.session.redo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
    },
  );

  it("keeps ID-based bindings stable through sheet rename and reorder history", () => {
    const fixture = createObjectStructuralIntegrityFixture();
    const before = takeObjectStructuralIntegritySnapshot(fixture);
    const durableIdentity = takeObjectStructuralDurableIdentity(fixture);
    const durableReferences = takeObjectStructuralDurableReferences(fixture);

    expect(fixture.session.sheets.renameSheet(fixture.sourceSheetId, "Inputs"))
      .toBe(true);
    const renamedSource = takeObjectStructuralIntegritySnapshot(fixture);
    expect(renamedSource.sheetNames.source).toBe("Inputs");
    expect(takeObjectStructuralDurableIdentity(fixture)).toEqual(durableIdentity);
    expect(takeObjectStructuralDurableReferences(fixture)).toEqual(durableReferences);
    expect(chartSemantics(renamedSource.chartData)).toEqual(chartSemantics(before.chartData));
    expect(chartSemantics(renamedSource.pivotChartData))
      .toEqual(chartSemantics(before.pivotChartData));
    fixture.session.undo();
    expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
    fixture.session.redo();
    expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(renamedSource);

    expect(fixture.session.sheets.renameSheet(fixture.reportSheetId, "Dashboard"))
      .toBe(true);
    const renamedReport = takeObjectStructuralIntegritySnapshot(fixture);
    expect(renamedReport.sheetNames.report).toBe("Dashboard");
    expect(takeObjectStructuralDurableIdentity(fixture)).toEqual(durableIdentity);
    expect(takeObjectStructuralDurableReferences(fixture)).toEqual(durableReferences);
    fixture.session.undo();
    expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(renamedSource);
    fixture.session.redo();
    expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(renamedReport);

    expect(fixture.session.sheets.moveSheet(fixture.archiveSheetId, 0)).toBe(true);
    const reordered = takeObjectStructuralIntegritySnapshot(fixture);
    expect(reordered.sheetOrder[0]).toBe(fixture.archiveSheetId);
    expect(takeObjectStructuralDurableIdentity(fixture)).toEqual(durableIdentity);
    expect(takeObjectStructuralDurableReferences(fixture)).toEqual(durableReferences);
    fixture.session.undo();
    expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(renamedReport);
    fixture.session.redo();
    expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(reordered);
  });

  it("restores durable table formulas through sheet rename history", () => {
    const fixture = createObjectStructuralIntegrityFixture();
    fixture.engine.setCellInput(fixture.archiveSheetId, 0, 0, "10");
    fixture.engine.setCellInput(
      fixture.sourceSheetId,
      3,
      4,
      "=Archive!$A$1",
    );
    const document = fixture.engine.createDocumentSnapshot();
    const durableColumn = document.tables![fixture.tableId]!.columns[2]!;
    durableColumn.total = {
      customFormula: "=Archive!$A$1",
      function: "sum",
    };
    fixture.engine.replaceDocument(document);
    expect(fixture.engine.getTable(fixture.tableId)?.columns[2]).toMatchObject({
      calculatedFormula: "=Archive!$A$1",
      total: { customFormula: "=Archive!$A$1" },
    });
    expect(fixture.engine.getCellData(fixture.sourceSheetId, 5, 4)?.input)
      .toBe("=Archive!$A$1");

    expect(fixture.session.sheets.renameSheet(fixture.archiveSheetId, "Vault"))
      .toBe(true);
    expect(fixture.engine.getTable(fixture.tableId)?.columns[2]).toMatchObject({
      calculatedFormula: "=Vault!$A$1",
      total: { customFormula: "=Vault!$A$1" },
    });
    expect(fixture.engine.getCellData(fixture.sourceSheetId, 5, 4)?.input)
      .toBe("=Vault!$A$1");

    fixture.session.undo();
    expect(fixture.engine.getTable(fixture.tableId)?.columns[2]).toMatchObject({
      calculatedFormula: "=Archive!$A$1",
      total: { customFormula: "=Archive!$A$1" },
    });
    expect(fixture.engine.getCellData(fixture.sourceSheetId, 5, 4)?.input)
      .toBe("=Archive!$A$1");

    fixture.session.redo();
    expect(fixture.engine.getTable(fixture.tableId)?.columns[2]).toMatchObject({
      calculatedFormula: "=Vault!$A$1",
      total: { customFormula: "=Vault!$A$1" },
    });
    fixture.engine.setCellInput(fixture.sourceSheetId, 6, 2, "North");
    expect(fixture.engine.getTable(fixture.tableId)?.range.end).toEqual({
      row: 6,
      col: 4,
    });
    expect(fixture.engine.getCellData(fixture.sourceSheetId, 6, 4)?.input)
      .toBe("=Vault!$A$1");
  });

  it("keeps PivotChart and slicer bindings stable when a PivotTable moves", () => {
    const fixture = createObjectStructuralIntegrityFixture();
    const before = takeObjectStructuralIntegritySnapshot(fixture);
    const durableIdentity = takeObjectStructuralDurableIdentity(fixture);

    expect(fixture.session.pivotTables.dispatchCommand({
      destination: {
        anchor: "C9",
        kind: "existingSheet",
        sheetId: fixture.archiveSheetId,
      },
      kind: "movePivotTable",
      pivotTableId: fixture.pivotTableId,
    })).toEqual({
      changed: true,
      ok: true,
      pivotTableId: fixture.pivotTableId,
    });
    const moved = takeObjectStructuralIntegritySnapshot(fixture);
    expect(moved.pivotTable).toMatchObject({
      anchor: { row: 8, col: 2 },
      id: fixture.pivotTableId,
      sheetId: fixture.archiveSheetId,
      sourceId: fixture.pivotSourceId,
    });
    expect(takeObjectStructuralDurableIdentity(fixture)).toEqual({
      ...durableIdentity,
      pivotTable: {
        ...durableIdentity.pivotTable,
        sheetId: fixture.archiveSheetId,
      },
    });
    expect(chartSemantics(moved.pivotChartData)).toEqual(chartSemantics(before.pivotChartData));
    expect(moved.pivotChart).toEqual(before.pivotChart);
    expect(moved.slicer).toEqual(before.slicer);

    fixture.session.undo();
    expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
    fixture.session.redo();
    expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(moved);
  });

  it.each(["chartId", "pivotChartId", "slicerId"] as const)(
    "moves the anchored %s without changing durable bindings and restores history",
    (objectIdKey) => {
      const fixture = createObjectStructuralIntegrityFixture();
      const before = takeObjectStructuralIntegritySnapshot(fixture);
      const durableIdentity = takeObjectStructuralDurableIdentity(fixture);
      const objectId = fixture[objectIdKey];
      const beforeObject = fixture.engine.getSheetObject(objectId);
      if (!beforeObject) throw new Error("Expected movable object.");

      expect(fixture.session.sheetObjects.moveObject(objectId, 7, 11)).not.toBeNull();
      const moved = takeObjectStructuralIntegritySnapshot(fixture);
      const movedObject = fixture.engine.getSheetObject(objectId);
      if (!movedObject) throw new Error("Expected moved object.");
      expectObjectAnchorMove(beforeObject, movedObject, 7, 11);
      expect(takeObjectStructuralDurableIdentity(fixture)).toEqual(durableIdentity);
      expect(chartSemantics(moved.chartData)).toEqual(chartSemantics(before.chartData));
      expect(chartSemantics(moved.pivotChartData))
        .toEqual(chartSemantics(before.pivotChartData));

      fixture.session.undo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
      fixture.session.redo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(moved);
    },
  );
});
