import { describe, expect, it, vi } from "vitest";
import {
  createObjectStructuralIntegrityFixture,
  takeObjectStructuralDurableIdentity,
  takeObjectStructuralIntegritySnapshot,
} from "./helpers/workbook-object-structural-integrity";

vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});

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

function expectObjectAnchorMove(
  before: NonNullable<ReturnType<typeof takeObjectStructuralIntegritySnapshot>["chart"]>,
  after: NonNullable<ReturnType<typeof takeObjectStructuralIntegritySnapshot>["chart"]>,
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
  it("keeps PivotChart and slicer bindings stable when a PivotTable moves", async () => {
    const fixture = await createObjectStructuralIntegrityFixture();
    try {
    const before = takeObjectStructuralIntegritySnapshot(fixture);
    const beforeDocument = fixture.session.snapshot().workbook.document();
    const durableIdentity = takeObjectStructuralDurableIdentity(fixture);

    expect(await fixture.session.execute({kind: "session.movePivotReport", pivotId: fixture.pivotTableId,
      sheetId: fixture.reportSheetId, expectedRevision: fixture.session.snapshot().workbook.revision,
      destinationSheetId: fixture.archiveSheetId, anchor: "C9"})).toMatchObject({status: "committed"});
    const moved = takeObjectStructuralIntegritySnapshot(fixture);
    const movedDocument = fixture.session.snapshot().workbook.document();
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

    await fixture.session.undo();
    expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
    expect(fixture.session.snapshot().workbook.document()).toEqual(beforeDocument);
    await fixture.session.redo();
    expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(moved);
    expect(fixture.session.snapshot().workbook.document()).toEqual(movedDocument);
    } finally {fixture.session.dispose();}
  });

  it.each(["chartId", "pivotChartId", "slicerId"] as const)(
    "moves the anchored %s without changing durable bindings and restores history",
    async (objectIdKey) => {
      const fixture = await createObjectStructuralIntegrityFixture();
    try {
      const before = takeObjectStructuralIntegritySnapshot(fixture);
    const beforeDocument = fixture.session.snapshot().workbook.document();
      const durableIdentity = takeObjectStructuralDurableIdentity(fixture);
      const objectId = fixture[objectIdKey];
      const beforeObject = fixture.session.snapshot().workbook.object(objectId);
      if (!beforeObject) throw new Error("Expected movable object.");

      expect(await fixture.session.execute({
        kind: beforeObject.kind === "slicer" ? "session.setSlicerAnchor" : "session.setChartAnchor",
        objectId, sheetId: beforeObject.sheetId, expectedRevision: fixture.session.snapshot().workbook.revision,
        anchor: {...beforeObject.anchor, offsetX: beforeObject.anchor.offsetX + 7, offsetY: beforeObject.anchor.offsetY + 11},
      })).toMatchObject({status: "committed"});
      const moved = takeObjectStructuralIntegritySnapshot(fixture);
    const movedDocument = fixture.session.snapshot().workbook.document();
      const movedObject = fixture.session.snapshot().workbook.object(objectId);
      if (!movedObject) throw new Error("Expected moved object.");
      expectObjectAnchorMove(beforeObject, movedObject, 7, 11);
      expect(takeObjectStructuralDurableIdentity(fixture)).toEqual(durableIdentity);
      expect(chartSemantics(moved.chartData)).toEqual(chartSemantics(before.chartData));
      expect(chartSemantics(moved.pivotChartData))
        .toEqual(chartSemantics(before.pivotChartData));

      await fixture.session.undo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(before);
    expect(fixture.session.snapshot().workbook.document()).toEqual(beforeDocument);
      await fixture.session.redo();
      expect(takeObjectStructuralIntegritySnapshot(fixture)).toEqual(moved);
    expect(fixture.session.snapshot().workbook.document()).toEqual(movedDocument);
    } finally {fixture.session.dispose();}
    },
  );
});
