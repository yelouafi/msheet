import { buildDateSerial } from "@msheet/core/temporal";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import { describe, expect, it } from "vitest";
import {
  createPivotRangeSource,
} from "@msheet/pivot";
import {
  SpreadsheetEngine,
} from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

function createFixture() {
  const engine = new SpreadsheetEngine({ cols: 14, persistence: null, rows: 30 });
  const session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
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
  const sourceId = "session-timeline-source";
  engine.addPivotSource(createPivotRangeSource({
    id: sourceId,
    sheetId,
    range: { start: { row: 0, col: 0 }, end: { row: 4, col: 2 } },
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
  session.selection.setActiveCell({ row: 8, col: 0 });
  return {
    dateFieldId: `${sourceId}:field:1`,
    engine,
    pivotTableId: created.pivotTable.id,
    session,
  };
}

function grandTotal(engine: SpreadsheetEngine, pivotTableId: string): number | null {
  const value = engine.getPivotTableResultState(pivotTableId)?.result?.cells
    .find((cell) => cell.role === "grandTotal")?.value;
  return value && isNumericValue(value) ? numericToApproxNumber(value) : null;
}

describe("Pivot timeline session", () => {
  it("owns interval buckets, contiguous range commands, and history", () => {
    const { dateFieldId, engine, pivotTableId, session } = createFixture();
    expect(session.sheetObjects.getPivotTimelineInsertReadModel()).toMatchObject({
      pivotTableId,
      fields: [{ id: dateFieldId, name: "Date", kind: "date" }],
    });
    const createCommand = session.sheetObjects
      .getPivotTimelineInsertReadModel()?.fields[0]?.command;
    expect(session.sheetObjects.dispatchCommand(createCommand)).toBe(true);

    let readModel = session.sheetObjects.getPivotSlicerReadModel();
    expect(readModel).toMatchObject({
      presentation: "timeline",
      timeline: {
        level: "month",
        buckets: [
          { key: "month:2024-01", count: 1, isSelected: true },
          { key: "month:2024-02", count: 1, isSelected: true },
          { key: "month:2024-04", count: 1, isSelected: true },
          { key: "month:2025-01", count: 1, isSelected: true },
        ],
      },
    });
    const april = readModel?.timeline?.buckets[2];
    expect(session.sheetObjects.dispatchCommand(april?.selectCommand)).toBe(true);
    expect(grandTotal(engine, pivotTableId)).toBe(30);

    readModel = session.sheetObjects.getPivotSlicerReadModel();
    const january2025 = readModel?.timeline?.buckets[3];
    expect(session.sheetObjects.dispatchCommand(january2025?.extendCommand)).toBe(true);
    expect(grandTotal(engine, pivotTableId)).toBe(70);

    readModel = session.sheetObjects.getPivotSlicerReadModel();
    const yearCommand = readModel?.timeline?.levelOptions.find(
      (option) => option.level === "year",
    )?.command;
    expect(session.sheetObjects.dispatchCommand(yearCommand)).toBe(true);
    expect(session.sheetObjects.getPivotSlicerReadModel()?.timeline?.level).toBe("year");
    session.undo();
    expect(session.sheetObjects.getPivotSlicerReadModel()?.timeline?.level).toBe("month");
  });
});
