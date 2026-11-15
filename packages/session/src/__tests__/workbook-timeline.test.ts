import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookTimelineReadModel} from "../workbook-timeline";
import {getWorkbookSlicerInsertionReadModel} from "../workbook-slicer-insertion";
async function fixture(dates = ["45292", "45306", "45323", "45383"], displayFormat = "yyyy-mm-dd") {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Date\tSales\n" + dates.map((date, index) => `${date}\t${(index + 1) * 10}`).join("\n"));
  await session.execute({kind: "cells.format", sheetId, writes: [1, 2, 3, 4].map(row => ({row, col: 0, format: {displayFormat}}))});
  expect((await session.execute({kind: "pivot.create", sheetId, name: "Dates", anchor: {row: 0, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 4, col: 1}}, fieldIds: ["date", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const read = getWorkbookSlicerInsertionReadModel(session.snapshot(), "pivot-1");
  if (!read.enabled || !read.fields[0].timelineDefinition) throw new Error("Expected timeline insertion");
  expect(read.fields[1].timelineDefinition).toBeNull();
  expect(read.fields[0].timelineDefinition.name).toBe("Date");
  expect((await session.execute({kind: "session.insertSlicer", expectedRevision: read.expectedRevision, definition: {...read.fields[0].timelineDefinition,
    anchor: {cell: {row: 3, col: 5}, offsetX: 0, offsetY: 0, width: 420, height: 190}}})).status).toBe("committed");
  return session;
}
function timeline(session: ReturnType<typeof createWorkbookSession>) {
  const model = getWorkbookTimelineReadModel(session.snapshot(), "object-1");
  if (!model) throw new Error("Expected timeline"); return model;
}
it("groups source dates and selects inclusive month ranges with exact undo and stale guards", async () => {
  const session = await fixture(), initial = timeline(session), before = session.snapshot().workbook.document();
  expect(initial.buckets.map(bucket => [bucket.key, bucket.count])).toEqual([["month:2024-01", 2], ["month:2024-02", 1], ["month:2024-04", 1]]);
  const selected = initial.buckets[1].selectCommand!;
  expect((await session.execute(selected)).status).toBe("committed");
  expect(timeline(session).buckets.map(bucket => bucket.selected)).toEqual([false, true, false]);
  expect(session.snapshot().workbook.cells("sheet-1", {start: {row: 0, col: 5}, end: {row: 3, col: 7}}).map(cell => cell.cell.value)).toContainEqual({kind: "number", value: 30});
  await session.execute(timeline(session).buckets[0].extendCommand!);
  expect(timeline(session).buckets.map(bucket => bucket.selected)).toEqual([true, true, false]);
  expect(await session.execute(selected)).toMatchObject({status: "rejected", code: "staleRevision"});
  await session.undo(); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  expect(initial.buckets.every(bucket => bucket.selected)).toBe(true); session.dispose();
});
it("changes intervals without changing filters and rejects unavailable range endpoints", async () => {
  const session = await fixture();
  await session.execute(timeline(session).buckets[0].selectCommand!);
  const before = session.snapshot().workbook.document();
  await session.execute(timeline(session).levelOptions.find(option => option.level === "quarter")!.command!);
  expect(timeline(session).buckets.map(bucket => [bucket.label, bucket.selected])).toEqual([["Q1 2024", true], ["Q2 2024", false]]);
  expect(session.snapshot().workbook.document().pivotTables).toEqual(before.pivotTables);
  const command = timeline(session).buckets[0].selectCommand!;
  expect(await session.execute({...command, startBucketKey: "missing"})).toMatchObject({status: "rejected", code: "invalidTimelineRange"});
  expect(await session.execute({...command, level: "day"})).toMatchObject({status: "rejected", code: "invalidTimelineRange"});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});

it("combines timestamps within a day and preserves all members when selecting a year", async () => {
  const session = await fixture(["45292.25", "45292.75", "45323", "45383"], "yyyy-mm-dd hh:mm");
  await session.execute(timeline(session).levelOptions.find(option => option.level === "day")!.command!);
  expect(timeline(session).buckets.map(bucket => [bucket.key, bucket.count])).toEqual([["day:2024-01-01", 2], ["day:2024-02-01", 1], ["day:2024-04-01", 1]]);
  await session.execute(timeline(session).buckets[0].selectCommand!);
  expect(session.snapshot().workbook.slicerMembers("object-1")?.members.filter(member => member.selected)).toHaveLength(2);
  await session.execute(timeline(session).levelOptions.find(option => option.level === "year")!.command!);
  expect(timeline(session).buckets.map(bucket => [bucket.key, bucket.count])).toEqual([["year:2024", 4]]);
  await session.execute(timeline(session).buckets[0].selectCommand!);
  expect(session.snapshot().workbook.slicerMembers("object-1")?.members.every(member => member.selected)).toBe(true);
  session.dispose();
});

it('timeline publishes Excel year/month buckets and the January-zero day key', async () => {
  const session = await fixture(['0', '1', '60', '61']);
  try {
    expect(timeline(session).buckets).toHaveLength(3);
    expect(timeline(session).buckets.map(b => [b.key, b.count, b.label])).toEqual([
      ['month:1900-01', 2, 'Jan 1900'], ['month:1900-02', 1, 'Feb 1900'], ['month:1900-03', 1, 'Mar 1900'],
    ]);
    await session.execute(timeline(session).levelOptions.find(option => option.level === 'day')!.command!);
    expect(timeline(session).buckets).toHaveLength(4);
    expect(timeline(session).buckets.map(b => [b.key, b.label])).toEqual([
      ['day:1900-01-00', '0 Jan 1900'], ['day:1900-01-01', '1 Jan 1900'],
      ['day:1900-02-29', '29 Feb 1900'], ['day:1900-03-01', '1 Mar 1900'],
    ]);
    await session.execute(timeline(session).levelOptions.find(option => option.level === 'year')!.command!);
    expect(timeline(session).buckets).toHaveLength(1);
    expect(timeline(session).buckets.map(b => [b.key, b.count])).toEqual([['year:1900', 4]]);
  } finally {session.dispose();}
});
