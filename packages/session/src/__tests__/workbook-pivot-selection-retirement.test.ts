import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, getWorkbookPivotSelectionReadModel} from "../runtime";
async function fixture(hierarchy = false) {
  const s = createWorkbookSession({rows: hierarchy ? 30 : 20, cols: 10}, error => {throw error;});
  try {
    expect(await s.pasteText(hierarchy ? "Region\tCity\tSales\nEast\tBoston\t20\nEast\tCambridge\t10\nWest\tMiami\t30" : "Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30")).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: hierarchy ? 3 : 2, col: 2}}]});
    await s.clearHistory();
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    return s;
  } catch (error) {s.dispose(); throw error;}
}

it("selects the original labels, values and full report without workbook or history changes", async () => {
  const s = await fixture();
  try {
    const before = s.snapshot(), model = getWorkbookPivotSelectionReadModel(before)!;
    expect(model.options.map(option => [option.target, option.enabled])).toEqual([["report", true], ["labels", true], ["values", true]]);
    const cases = [
      {target: "values", activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 3, col: 2}}]},
      {target: "labels", activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 2}}, {start: {row: 1, col: 0}, end: {row: 3, col: 0}}]},
      {target: "report", activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 2}}]},
    ];
    for (const {target, activeCell, ranges} of cases) {
      expect(await s.execute(model.options.find(option => option.target === target)!.command)).toMatchObject({status: "unchanged"});
      expect(s.snapshot().selection).toEqual({activeCell, ranges});
      expect(s.snapshot().workbook).toBe(before.workbook);
      expect(s.snapshot().history).toEqual(before.history);
    }
    s.goTo("J11"); expect(getWorkbookPivotSelectionReadModel(s.snapshot())).toBeNull();
    const outside = s.snapshot();
    expect(await s.execute(model.options[0].command)).toMatchObject({status: "rejected"});
    expect(s.snapshot()).toBe(outside);
  } finally {s.dispose();}
});
it("rejects saved selection commands after a layout change and derives exact compact ranges afresh", async () => {
  const s = await fixture(true);
  try {
    const before = s.snapshot(), model = getWorkbookPivotSelectionReadModel(before)!;
    const values = model.options.find(option => option.target === "values")!.command;
    expect(await s.execute(values)).toMatchObject({status: "unchanged"});
    expect(s.snapshot().selection.ranges).toEqual([{start: {row: 1, col: 2}, end: {row: 4, col: 2}}]);
    const editor = getWorkbookPivotEditorReadModel(s.snapshot())!;
    expect(await s.execute(editor.presentation.reportLayout.options.find(option => option.layout === "compact")!.command!)).toMatchObject({status: "committed"});
    // Keep the active cell inside the new report so stale rejection cannot be
    // explained merely by navigation away from its owner.
    s.goTo("A1");
    const compact = s.snapshot();
    for (const option of model.options) {
      expect(await s.execute(option.command)).toMatchObject({status: "rejected"});
      expect(s.snapshot()).toBe(compact);
    }
    const fresh = getWorkbookPivotSelectionReadModel(s.snapshot())!;
    expect(await s.execute(fresh.options.find(option => option.target === "values")!.command)).toMatchObject({status: "unchanged"});
    expect(s.snapshot().selection).toEqual({activeCell: {row: 2, col: 1}, ranges: [
      {start: {row: 2, col: 1}, end: {row: 3, col: 1}}, {start: {row: 5, col: 1}, end: {row: 6, col: 1}},
    ]});
    expect(await s.execute(fresh.options.find(option => option.target === "report")!.command)).toMatchObject({status: "unchanged"});
    expect(s.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 6, col: 1}}]);
    expect(s.snapshot().workbook).toBe(compact.workbook);
    expect(s.snapshot().history).toEqual(compact.history);
    expect(compact.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(compact.workbook.document());
  } finally {s.dispose();}
});
