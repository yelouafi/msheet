import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel} from "../runtime";
import {synchronousPivotComputationExecutor} from "@msheet/pivot";
const sourceReads = vi.hoisted(() => vi.fn());
vi.mock("../../../workbook-runtime/src/features/pivot-source", async importOriginal => {
  const actual = await importOriginal<typeof import("../../../workbook-runtime/src/features/pivot-source")>();
  return {...actual, preparePivotSource: (...args: Parameters<typeof actual.preparePivotSource>) => {
    sourceReads(); return actual.preparePivotSource(...args);
  }};
});
async function fixture() {
  const gate = {hold: false, releases: [] as (() => void)[]};
  const execute = vi.fn((...args: Parameters<typeof synchronousPivotComputationExecutor.execute>) => {
    const computation = synchronousPivotComputationExecutor.execute(...args);
    const release = gate.hold ? new Promise<void>(resolve => gate.releases.push(resolve)) : Promise.resolve();
    return {...computation, result: Promise.all([computation.result, release]).then(([result]) => result)};
  });
  const s = createWorkbookSession({rows: 20, cols: 10, pivotComputationExecutor: {execute}}, error => {throw error;});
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
it.each(["refreshAll", "removeSales"] as const)("routes original %s through the asynchronous executor with atomic publication", async operation => {
  const {s, gate, execute} = await fixture();
  try {
    const initial = getWorkbookPivotEditorReadModel(s.snapshot())!, id = initial.pivotId;
    if (operation === "refreshAll") expect(await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 2, input: "25"}]})).toMatchObject({status: "committed"});
    const before = s.snapshot(), model = getWorkbookPivotEditorReadModel(before)!;
    const command = operation === "refreshAll" ? model.refreshAllCommand! : model.areas.find(area => area.area === "values")!.items[1].removeCommand!;
    if (operation === "removeSales") expect(model.areas.find(area => area.area === "values")!.items[1].fieldId).toBe(model.fields.find(field => field.name === "Sales")!.id);
    gate.hold = true; execute.mockClear(); sourceReads.mockClear();
    const pending = s.execute(command);
    expect(s.snapshot().workbook).toBe(before.workbook);
    expect(s.snapshot().history).toEqual(before.history);
    await vi.waitFor(() => expect(gate.releases).toHaveLength(1));
    expect(execute).toHaveBeenCalledOnce();
    expect(s.snapshot().workbook).toBe(before.workbook);
    expect(s.snapshot().workbook.document().results.pivots[id].resultRevision).toBe(before.workbook.document().results.pivots[id].resultRevision);
    expect(s.snapshot().pendingCommandCount).toBe(1);
    if (operation === "removeSales") expect(s.snapshot().workbook.pivotEditor(id)!.report.definition.measures).toHaveLength(2);
    if (operation === "removeSales") expect(sourceReads).not.toHaveBeenCalled();
    gate.hold = false; gate.releases[0]();
    expect(await pending).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(after.pendingCommandCount).toBe(0);
    expect(after.workbook.document().results.pivots[id].resultRevision).toBe(before.workbook.document().results.pivots[id].resultRevision + 1);
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    if (operation === "refreshAll") {
      expect(after.workbook.cell(initial.sheetId, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 25});
    } else {
      expect(sourceReads).not.toHaveBeenCalled();
      expect(after.workbook.document().results.pivots[id].sourceSnapshot).toEqual(before.workbook.document().results.pivots[id].sourceSnapshot);
      expect(after.workbook.pivotEditor(id)!.report.definition.measures.map(measure => measure.sourceFieldId)).toEqual([model.fields.find(field => field.name === "Units")!.id]);
      expect(after.workbook.cell(initial.sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 2});
      expect(after.workbook.cell(initial.sheetId, {row: 1, col: 2})).toBeUndefined();
    }
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    if (operation === "removeSales") expect(s.snapshot().workbook.pivotEditor(id)!.report.definition.measures).toHaveLength(2);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {gate.hold = false; gate.releases.forEach(release => release()); s.dispose();}
});
