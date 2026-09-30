import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createPivotRangeSource} from "@msheet/pivot";
import {createWorkbookSession, loadWorkbookSession} from "../runtime";
const sheetId = "sheet-1";
it.each(["merge", "pivot"] as const)("rejects original %s paste without document, history or clipboard mutation", async restriction => {
  let s = createWorkbookSession({rows: 24, cols: 12}, error => {throw error;});
  try {
    let source = {row: 0, col: 0}, target = {row: 3, col: 3};
    if (restriction === "merge") {
      await s.execute({kind: "cells.write", sheetId, writes: [{...source, input: "source"}]});
      s.selectCell(sheetId, source); expect(s.copySelection()).toMatchObject({status: "copied"});
      const range = {start: target, end: {row: 4, col: 3}};
      expect(await s.execute({kind: "cells.merge", sheetId, range, mode: "all", coveredContent: "reject"})).toMatchObject({status: "committed"});
      expect(Object.values(s.snapshot().workbook.sheet(sheetId).merges)).toContainEqual(range);
    } else {
      expect(await s.pasteText("Region\tSales\nNorth\t10\nSouth\t20")).toMatchObject({status: "committed"});
      const sourceId = "range-mutation-pivot-source", document = JSON.parse(JSON.stringify(s.snapshot().workbook.document()));
      document.pivotSources[sourceId] = createPivotRangeSource({id: sourceId, sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}});
      const loaded = loadWorkbookSession(document, {}, error => {throw error;});
      if (loaded.status !== "loaded") throw Error("Expected original Pivot source fixture");
      s.dispose(); s = loaded.session;
      expect(await s.execute({kind: "pivot.create", sheetId, name: "Report", anchor: {row: 7, col: 0}, source: {kind: "existing", sourceId}, definition: {
        rowFieldIds: [`${sourceId}:field:1`], columnFieldIds: [], filters: [], measures: [{id: "range-mutation-sales-sum", sourceFieldId: `${sourceId}:field:2`, caption: "Sum of Sales", summarizeBy: "sum"}],
      }})).toMatchObject({status: "committed"});
      source = {row: 0, col: 5}; target = {row: 8, col: 0};
      await s.execute({kind: "cells.write", sheetId, writes: [{...source, input: "paste source"}]});
      const report = s.snapshot().workbook.pivotReports()[0];
      expect(report.anchor).toEqual({row: 7, col: 0}); expect(report.range).not.toBeNull();
      expect(s.snapshot().workbook.pivotResultForRange(sheetId, report.range!)).not.toBeNull();
      expect(s.snapshot().workbook.cell(sheetId, target)).toBeDefined();
      s.selectCell(sheetId, source); expect(s.copySelection()).toMatchObject({status: "copied"});
    }
    await s.clearHistory(); s.selectCell(sheetId, target);
    const before = s.snapshot(), exported = s.exportClipboardDocuments(), publications: unknown[] = [];
    const stop = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) publications.push(snapshot.workbook);});
    try {const outcome = await s.pasteClipboard(); expect(outcome).toMatchObject({status: "rejected", code: "invalidRangeCopy"});} finally {stop();}
    expect(s.snapshot()).toEqual(before); expect(s.snapshot().workbook).toBe(before.workbook);
    expect(s.snapshot().history).toMatchObject({undoDepth: 0, redoDepth: 0});
    expect(s.snapshot().clipboard).toBe(before.clipboard); expect(s.exportClipboardDocuments()).toEqual(exported); expect(publications).toEqual([]);
    if (restriction === "merge") expect(s.snapshot().workbook.cell(sheetId, target)).toBeUndefined();
  } finally {s.dispose();}
});
