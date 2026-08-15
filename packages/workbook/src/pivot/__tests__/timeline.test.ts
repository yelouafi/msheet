import { buildDateSerial } from "@msheet/core/temporal";
import { describe, expect, it } from "vitest";
import {
  createPivotRangeSource,
  SpreadsheetEngine,
  type PersistedState,
} from "../../index";

function createFixture() {
  let persisted: PersistedState | null = null;
  const persistence = {
    load: () => persisted,
    save: (state: PersistedState) => {
      persisted = structuredClone(state);
    },
  };
  const engine = new SpreadsheetEngine({
    cols: 14,
    persistence,
    rows: 30,
  });
  const sheetId = engine.getState().sheetOrder[0]!;
  const dates = [
    buildDateSerial(2024, 1, 5),
    buildDateSerial(2024, 2, 10),
    buildDateSerial(2024, 4, 2),
    buildDateSerial(2025, 1, 10),
  ];
  [
    ["Date", "Product", "Sales"],
    [String(dates[0]), "Apples", "10"],
    [String(dates[1]), "Pears", "20"],
    [String(dates[2]), "Apples", "30"],
    [String(dates[3]), "Pears", "40"],
  ].forEach((values, row) => {
    values.forEach((value, col) => engine.setCellInput(sheetId, row, col, value));
  });
  engine.formatCells(
    sheetId,
    dates.map((_, index) => ({ row: index + 1, col: 0 })),
    { displayFormat: "yyyy-mm-dd" },
  );
  const sourceId = "timeline-source";
  engine.addPivotSource(createPivotRangeSource({
    id: sourceId,
    sheetId,
    range: {
      start: { row: 0, col: 0 },
      end: { row: 4, col: 2 },
    },
  }));
  const created = engine.createPivotTable({
    sourceId,
    sheetId,
    anchor: { row: 8, col: 0 },
    definition: {
      rowFieldIds: [`${sourceId}:field:2`],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: "sales-sum",
        sourceFieldId: `${sourceId}:field:3`,
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
    },
  });
  if (!created.ok) throw new Error("Expected PivotTable creation.");
  return {
    dateFieldId: `${sourceId}:field:1`,
    dates,
    engine,
    persisted: () => persisted,
    pivotTableId: created.pivotTable.id,
    productFieldId: `${sourceId}:field:2`,
    sheetId,
    sourceId,
  };
}

describe("Pivot timeline workbook lifecycle", () => {
  it("creates only for date fields and persists its interval on slicer infrastructure", () => {
    const {
      dateFieldId,
      engine,
      persisted,
      pivotTableId,
      productFieldId,
      sheetId,
      sourceId,
    } = createFixture();
    expect(engine.createPivotTimelineSheetObject(sheetId, {
      anchor: { cell: { row: 8, col: 4 } },
      fieldId: productFieldId,
      pivotTableId,
    })).toBeNull();

    const timeline = engine.createPivotTimelineSheetObject(sheetId, {
      anchor: { cell: { row: 8, col: 4 }, height: 190, width: 420 },
      fieldId: dateFieldId,
      pivotTableId,
    });
    expect(timeline).toMatchObject({
      kind: "slicer",
      slicer: {
        fieldId: dateFieldId,
        pivotTableIds: [pivotTableId],
        presentation: "timeline",
        sourceId,
        timelineLevel: "month",
      },
    });
    if (!timeline) throw new Error("Expected timeline creation.");

    expect(engine.setPivotTimelineLevel(timeline.id, "quarter")).toMatchObject({
      slicer: { presentation: "timeline", timelineLevel: "quarter" },
    });
    expect(persisted()?.sheetObjects?.[timeline.id]).toMatchObject({
      slicer: { presentation: "timeline", timelineLevel: "quarter" },
    });
  });
});
