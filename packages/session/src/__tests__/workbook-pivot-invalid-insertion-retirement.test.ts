import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, canInsertWorkbookPivot, type WorkbookPivotInsertionDraft} from "../runtime";

it("rejects invalid placement, disjoint selection and empty sources without consuming workbook state", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  const empty = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    expect(await session.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30")).toMatchObject({status: "committed"});
    session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    await session.clearHistory();
    const draft = {name: "PivotTable1", initialFieldPlacement: "automatic" as const, destination: {kind: "newSheet" as const, name: "Report"}};
    const before = session.snapshot(), insertion = createWorkbookPivotInsertion(session);
    try {
      expect(insertion.read().enabled).toBe(true);
      expect(await insertion.submit({...draft, initialFieldPlacement: "invalid"} as unknown as WorkbookPivotInsertionDraft)).toMatchObject({status: "rejected", code: "invalidPivotInsertion"});
      expect(session.snapshot().workbook).toBe(before.workbook);
      expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(session.snapshot().history).toEqual(before.history);
      expect(session.snapshot().selection).toEqual(before.selection);
    } finally {insertion.dispose();}
    session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [
      {start: {row: 0, col: 0}, end: {row: 2, col: 2}},
      {start: {row: 4, col: 4}, end: {row: 4, col: 4}},
    ]});
    for (const [owner, code] of [[session, "invalidSelection"], [empty, "emptySource"]] as const) {
      const captured = owner.snapshot(), unavailable = createWorkbookPivotInsertion(owner);
      try {
        if (owner === session) expect(canInsertWorkbookPivot(captured)).toBe(false);
        // A blank selection still drafts (its dialog can pick a source), but without one nothing is created.
        expect(unavailable.read()).toMatchObject(owner === session ? {enabled: false, code, draft: null} : {enabled: false, code, draft: {name: "PivotTable 1"}});
        expect(await unavailable.submit(draft)).toMatchObject({status: "rejected", code: owner === session ? "invalidPivotInsertion" : "invalidPivotSource"});
        expect(owner.snapshot().workbook).toBe(captured.workbook);
        expect(owner.snapshot().workbook.document()).toEqual(captured.workbook.document());
        expect(owner.snapshot().history).toEqual(captured.history);
        expect(owner.snapshot().selection).toEqual(captured.selection);
        expect(owner.snapshot().workbook.pivotReports()).toEqual([]);
        expect(owner.snapshot().workbook.document().pivotSources).toEqual({});
        expect(owner.snapshot().workbook.sheets).toHaveLength(1);
      } finally {unavailable.dispose();}
    }
    session.select("sheet-1", before.selection);
    const valid = createWorkbookPivotInsertion(session);
    try {expect(await valid.submit(draft)).toMatchObject({status: "committed"});}
    finally {valid.dispose();}
    const after = session.snapshot();
    expect(after.workbook.pivotReports()).toMatchObject([{id: "pivot-1", sourceId: "pivot-source-1", sheetId: "sheet-2"}]);
    expect(after.history.undoDepth).toBe(1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose(); empty.dispose();}
});
