import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel} from "../runtime";
import {synchronousPivotComputationExecutor} from "@msheet/pivot";
async function fixture() {
  const gate = {hold: false, releases: [] as (() => void)[]};
  const execute = vi.fn((...args: Parameters<typeof synchronousPivotComputationExecutor.execute>) => {
    const computation = synchronousPivotComputationExecutor.execute(...args);
    const release = gate.hold ? new Promise<void>(resolve => gate.releases.push(resolve)) : Promise.resolve();
    return {...computation, result: Promise.all([computation.result, release]).then(([result]) => result)};
  });
  const s = createWorkbookSession({rows: 30, cols: 14, pivotComputationExecutor: {execute}}, error => {throw error;});
  try {
    expect(await s.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30")).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    await s.clearHistory();
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    return {s, gate, execute};
  } catch (error) {s.dispose(); throw error;}
}
it.each([0, 1])("publishes two original shared-source reports separately at history capacity (first=%s)", async first => {
  const {s, gate} = await fixture(), pending: Promise<unknown>[] = [];
  try {
    const initial = getWorkbookPivotEditorReadModel(s.snapshot())!, firstId = initial.pivotId;
    expect(await s.execute({kind: "pivot.create", name: "Second", sheetId: initial.sheetId, anchor: {row: 0, col: 6},
      source: {kind: "existing", sourceId: initial.source.id}, definition: initial.report.definition})).toMatchObject({status: "committed"});
    const secondId = s.snapshot().workbook.pivotReports().find(report => report.id !== firstId)!.id;
    const ids = [firstId, secondId];
    const mode = (id: string) => s.snapshot().workbook.pivotEditor(id)!.report.definition.grandTotalMode;
    const command = (id: string, mode: "off" | "rowsOnly") => {
      const model = getWorkbookPivotEditorReadModel(s.snapshot(), id)!;
      return model.presentation.grandTotals.options.find(option => option.mode === mode)!.command!;
    };
    for (let index = 0; index < 50; index++) expect(await s.execute(command(firstId, index % 2 === 0 ? "off" : "rowsOnly"))).toMatchObject({status: "committed"});
    const before = s.snapshot();
    expect(before.history.undoDepth).toBe(50);
    expect([mode(firstId), mode(secondId)]).toEqual(["rowsOnly", "rowsAndColumns"]);
    gate.hold = true;
    const operations = ids.map(id => s.execute(command(id, "off"))); pending.push(...operations);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(2));
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    gate.releases[first](); expect(await operations[first]).toMatchObject({status: "committed"});
    const middle = s.snapshot();
    expect(mode(ids[first])).toBe("off");
    expect(mode(ids[1 - first])).toBe(first === 0 ? "rowsAndColumns" : "rowsOnly");
    expect(middle.history.undoDepth).toBe(50); expect(middle.pendingCommandCount).toBe(1);
    gate.hold = false; gate.releases[1 - first](); expect(await operations[1 - first]).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect([mode(firstId), mode(secondId)]).toEqual(["off", "off"]);
    expect(after.history.undoDepth).toBe(50); expect(after.pendingCommandCount).toBe(0);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(middle.workbook.document());
    expect(mode(ids[first])).toBe("off"); expect(mode(ids[1 - first])).toBe(first === 0 ? "rowsAndColumns" : "rowsOnly");
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect([mode(firstId), mode(secondId)]).toEqual(["rowsOnly", "rowsAndColumns"]);
    expect(s.snapshot().history).toEqual({undoDepth: 48, redoDepth: 2});
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(middle.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(s.snapshot().history).toEqual({undoDepth: 50, redoDepth: 0});
  } finally {gate.hold = false; gate.releases.forEach(release => release()); s.cancelPendingCommands(); await Promise.allSettled(pending); s.dispose();}
});
