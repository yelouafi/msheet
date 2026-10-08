import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "../../workbook-session";
import {getWorkbookPivotEditorReadModel} from "../../workbook-pivot-editor";
const sheetId = "sheet-1", sourceId = "pivot-source-1";
const region = "sales-source:field:1", sales = "sales-source:field:2";
it("keeps both original shared-source reports when the unselected report cannot grow", async () => {
  const session = createWorkbookSession({rows: 30, cols: 10}, () => {});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"], ["North", "5"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))})).status).toBe("committed");
    const definition = {rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum" as const}]};
    expect((await session.execute({kind: "pivot.create", name: "First Sales", sheetId, anchor: {row: 5, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, fieldIds: [region, sales]}, definition})).status).toBe("committed");
    expect((await session.execute({kind: "pivot.create", name: "Second Sales", sheetId, anchor: {row: 10, col: 0}, source: {kind: "existing", sourceId}, definition})).status).toBe("committed");
    for (const write of [{row: 9, col: 0, input: "blocker"}, {row: 3, col: 0, input: "East"}, {row: 3, col: 1, input: "50"}])
      expect((await session.execute({kind: "cells.write", sheetId, writes: [write]})).status).toBe("committed");
    expect(session.snapshot().workbook.document().pivotSources[sourceId].revision).toBe(3);
    const before = session.snapshot(), notify = vi.fn(), stop = session.subscribe(notify);
    const outcome = await session.execute(getWorkbookPivotEditorReadModel(before, "pivot-2")!.refreshCommand!); stop();
    expect(outcome).toMatchObject({status: "rejected", code: "pivotCollision", pivotTableId: "pivot-1",
      blocking: {kind: "cell", bounds: {topLeft: {row: 9, col: 0}, bottomRight: {row: 9, col: 0}}}});
    expect(Object.isFrozen(outcome)).toBe(true);
    if (outcome.status !== "rejected") throw Error("Expected collision");
    expect(Object.isFrozen(outcome.blocking?.bounds.topLeft)).toBe(true);
    expect(session.snapshot()).toBe(before); expect(notify).not.toHaveBeenCalled();
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().workbook.document().pivotSources[sourceId].revision).toBe(before.workbook.document().pivotSources[sourceId].revision);
    for (const id of ["pivot-1", "pivot-2"]) {
      const report = session.snapshot().workbook.pivotEditor(id)!;
      expect(report.retained).toMatchObject({sourceRevision: 1, resultRevision: 1});
      expect(session.snapshot().workbook.cell(sheetId, report.retained!.range!.end)?.value).toEqual({kind: "number", value: 35});
    }
  } finally {session.dispose();}
});
