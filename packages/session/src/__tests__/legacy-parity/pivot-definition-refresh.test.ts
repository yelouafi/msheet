import {expect, it, vi} from "vitest";
import {createWorkbookSession, loadWorkbookSession, type WorkbookSessionCommand} from "../../workbook-session";
import {getWorkbookPivotEditorReadModel} from "../../workbook-pivot-editor";
const sheetId = "sheet-1", sourceId = "pivot-source-1", region = "sales-source:field:1", sales = "sales-source:field:2";
it("keeps the original definition edit report-owned and refreshes both source consumers together", async () => {
  const session = createWorkbookSession({rows: 30, cols: 10}, () => {});
  const commit = async (command: WorkbookSessionCommand) => expect((await session.execute(command)).status).toBe("committed");
  const definition = (summarizeBy: "sum" | "count") => ({rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: `sales-${summarizeBy}`, sourceFieldId: sales, caption: summarizeBy === "sum" ? "Sum of Sales" : "Count of Sales", summarizeBy}]});
  const retained = (id: string) => session.snapshot().workbook.pivotEditor(id)!.retained!;
  try {
    await commit({kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    for (const [row, name] of [[5, "First Report"], [10, "Second Report"]] as const)
      await commit({kind: "pivot.create", name, sheetId, anchor: {row, col: 0}, definition: definition("sum"), source: row === 5
        ? {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]} : {kind: "existing", sourceId}});
    const originalSecond = session.snapshot().workbook.pivotEditor("pivot-2");
    await commit({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: definition("count")}]});
    expect(session.snapshot().workbook.document().pivotSources[sourceId].revision).toBe(1);
    expect(retained("pivot-1")).toMatchObject({sourceRevision: 1, resultRevision: 2});
    expect(retained("pivot-2")).toMatchObject({sourceRevision: 1, resultRevision: 1});
    expect(session.snapshot().workbook.pivotEditor("pivot-2")).toEqual(originalSecond);
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "15"}]});
    const before = session.snapshot(), notify = vi.fn(), stop = session.subscribe(notify);
    await commit(getWorkbookPivotEditorReadModel(before, "pivot-1")!.refreshCommand!); stop();
    expect(notify).toHaveBeenCalledOnce(); expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(session.snapshot().workbook.document().pivotSources[sourceId].revision).toBe(2);
    expect(retained("pivot-1")).toMatchObject({sourceRevision: 2, resultRevision: 3});
    expect(retained("pivot-2")).toMatchObject({sourceRevision: 2, resultRevision: 2});
    for (const [id, value] of [["pivot-1", 2], ["pivot-2", 35]] as const)
      expect(session.snapshot().workbook.cell(sheetId, retained(id).range!.end)?.value).toEqual({kind: "number", value});
    const after = session.snapshot().workbook;
    expect((await session.undo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect((await session.redo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(after.document());
    const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(after.document())), {}, () => {}); expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error("Expected reload");
    try {expect(loaded.session.snapshot().workbook.document()).toEqual(after.document()); for (const id of ["pivot-1", "pivot-2"]) expect(loaded.session.snapshot().workbook.pivotEditor(id)).toEqual(after.pivotEditor(id));}
    finally {loaded.session.dispose();}
  } finally {session.dispose();}
});
