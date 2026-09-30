import {expect, it, vi} from "vitest";
import {buildDateSerial} from "@msheet/core/temporal";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, getWorkbookSlicerInsertionReadModel, getWorkbookTimelineReadModel} from "../runtime";

it("retains the original timeline buckets, contiguous selection, totals and full history", async () => {
  const session = createWorkbookSession({rows: 30, cols: 14}, error => {throw error;});
  try {
    const dates = [buildDateSerial(2024, 1, 5), buildDateSerial(2024, 2, 10), buildDateSerial(2024, 4, 2), buildDateSerial(2025, 1, 10)];
    expect(await session.pasteText("Date\tProduct\tSales\n" + dates.map((date, index) => `${date}\t${index % 2 ? "Pears" : "Apples"}\t${(index + 1) * 10}`).join("\n"))).toMatchObject({status: "committed"});
    expect(await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: dates.map((_, index) => ({row: index + 1, col: 0, format: {displayFormat: "yyyy-mm-dd"}}))})).toMatchObject({status: "committed"});
    expect(await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 8, col: 0},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 4, col: 2}}, fieldIds: ["date", "product", "sales"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["product"], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]},
    })).toMatchObject({status: "committed"});
    session.goTo("A9"); await session.clearHistory();
    const snapshots = [session.snapshot()];
    const total = () => session.snapshot().workbook.document().results.pivots["pivot-1"].result.cells.find(cell => cell.role === "grandTotal")?.value;
    const insertion = getWorkbookSlicerInsertionReadModel(session.snapshot(), "pivot-1");
    if (!insertion.enabled) throw Error("Expected timeline insertion");
    expect(insertion.fields.filter(field => field.timelineDefinition).map(field => [field.id, field.name])).toEqual([["date", "Date"]]);
    expect(session.snapshot().workbook.pivotEditor("pivot-1")!.retained!.sourceFields[0]).toMatchObject({id: "date", name: "Date", kind: "date"});
    expect(await session.execute({kind: "session.insertSlicer", expectedRevision: insertion.expectedRevision, definition: {...insertion.fields[0].timelineDefinition!, anchor: {cell: insertion.preferredCell, offsetX: 0, offsetY: 0, width: 420, height: 190}}})).toMatchObject({status: "committed"});
    snapshots.push(session.snapshot());
    const read = () => getWorkbookTimelineReadModel(session.snapshot(), "object-1")!;
    expect(read()).toMatchObject({level: "month", buckets: [
      {key: "month:2024-01", count: 1, selected: true}, {key: "month:2024-02", count: 1, selected: true},
      {key: "month:2024-04", count: 1, selected: true}, {key: "month:2025-01", count: 1, selected: true},
    ]});
    expect(total()).toEqual({kind: "number", value: 100});
    const captured = read();
    expect(await session.execute(captured.buckets[2].selectCommand!)).toMatchObject({status: "committed"});
    snapshots.push(session.snapshot()); expect(total()).toEqual({kind: "number", value: 30});
    expect(read().buckets.map(bucket => bucket.selected)).toEqual([false, false, true, false]);
    expect(await session.execute(read().buckets[3].extendCommand!)).toMatchObject({status: "committed"});
    snapshots.push(session.snapshot()); expect(total()).toEqual({kind: "number", value: 70});
    expect(read().buckets.map(bucket => bucket.selected)).toEqual([false, false, true, true]);
    expect(await session.execute(read().levelOptions.find(option => option.level === "year")!.command!)).toMatchObject({status: "committed"});
    snapshots.push(session.snapshot()); expect(read().level).toBe("year"); expect(total()).toEqual({kind: "number", value: 70});
    expect(session.snapshot().history.undoDepth).toBe(4);
    expect(captured.buckets.every(bucket => bucket.selected)).toBe(true);
    for (let index = snapshots.length - 2; index >= 0; index--) {
      await session.undo(); expect(session.snapshot().workbook.document()).toEqual(snapshots[index].workbook.document());
      if (index === 3) expect(read().level).toBe("month");
    }
    for (const snapshot of snapshots.slice(1)) {
      await session.redo(); expect(session.snapshot().workbook.document()).toEqual(snapshot.workbook.document());
    }
  } finally {session.dispose();}
});
