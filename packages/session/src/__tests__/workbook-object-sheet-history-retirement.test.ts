import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {loadWorkbookSession, type WorkbookSession, type WorkbookSessionCommand} from "../runtime";

import {createObjectStructuralIntegrityFixture} from "./helpers/workbook-object-structural-integrity";

function bindings(session: WorkbookSession) {
  const workbook = session.snapshot().workbook, document = workbook.document();
  const chartSemantics = (id: string) => {
    const data = workbook.chartData(id);
    if (!data) throw Error(`Expected resolved chart ${id}`);
    return {
      categories: data.categories,
      series: data.series.map(series => ({
        name: series.name, semanticKey: series.semanticKey, sourceIndex: series.sourceIndex,
        points: series.points.map(point => ({index: point.index, value: point.y.numericValue})),
      })),
    };
  };
  return {
    tables: document.tables,
    pivotSources: document.pivotSources,
    pivotTables: document.pivotTables,
    objects: document.sheetObjects,
    filters: document.sheets["sheet-1"].filters,
    chart: chartSemantics("object-1"),
    pivotChart: chartSemantics("object-2"),
  };
}

it("retains table, filter, chart, PivotChart and slicer bindings through sheet rename, reorder, history and reload", async () => {
  const {session,sourceSheetId,reportSheetId,archiveSheetId} = await createObjectStructuralIntegrityFixture();
  const execute = async (command: WorkbookSessionCommand) => expect(await session.execute(command)).toMatchObject({status: "committed"});
  try {
    const baseline = bindings(session);
    expect(baseline.chart.series.map(series => series.points.map(point => point.value)))
      .toEqual([[100, 120, 140], [40, 45, 50], [110, 130, 150]]);
    expect(baseline.pivotChart.series.length).toBeGreaterThan(0);
    for (const command of [
      {kind: "sheet.rename", sheetId: sourceSheetId, name: "Inputs"},
      {kind: "sheet.rename", sheetId: reportSheetId, name: "Dashboard"},
      {kind: "sheet.moveBefore", sheetId: archiveSheetId, beforeSheetId: sourceSheetId},
    ] satisfies WorkbookSessionCommand[]) {
      const before = session.snapshot();
      await execute(command);
      const after = session.snapshot();
      expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
      if (command.kind === "sheet.rename") expect(after.workbook.sheet(command.sheetId).name).toBe(command.name);
      else expect(after.workbook.sheets.map(sheet => sheet.id)).toEqual([archiveSheetId, sourceSheetId, reportSheetId]);
      expect(bindings(session)).toEqual(baseline);
      await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(bindings(session)).toEqual(baseline);
      await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
      expect(bindings(session)).toEqual(baseline);
    }
    const document = session.snapshot().workbook.document();
    const loaded = loadWorkbookSession(document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.session.snapshot().workbook.document()).toEqual(document);
      expect(bindings(loaded.session)).toEqual(baseline);
    } finally {loaded.session.dispose();}
  } finally {session.dispose();}
});
