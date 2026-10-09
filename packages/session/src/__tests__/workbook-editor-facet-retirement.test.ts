import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {synchronousPivotComputationExecutor, type PivotComputationExecutor} from "@msheet/pivot";
import {createWorkbookSession, getWorkbookCellShiftReadModel} from "../runtime";
import {getWorkbookPasteSpecialReadModel} from "../workbook-paste-special";
const sheetId = "sheet-1";
it("preserves the original selection and blocks shifts until the editor draft is canceled", async () => {
  const s = createWorkbookSession({rows: 12, cols: 12}, error => {throw error;});
  try {
    await s.pasteText("A\tB"); s.goTo("A1:B1"); const before = s.snapshot();
    s.beginEdit(); s.setEditInput("draft"); const editing = s.snapshot();
    expect(getWorkbookCellShiftReadModel(editing).options).toHaveLength(4);
    expect(getWorkbookCellShiftReadModel(editing).options.every(option => !option.enabled)).toBe(true);
    expect(await s.execute({kind: "session.shiftSelectionCells", axis: "row", operation: "insert"})).toMatchObject({status: "rejected"});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().editing).toEqual(editing.editing); expect(s.snapshot().history).toEqual(before.history);
    s.cancelEdit();
    expect(await s.execute({kind: "session.shiftSelectionCells", axis: "column", operation: "delete"})).toMatchObject({status: "committed"});
    const after = s.snapshot(); expect(after.selection).toEqual(before.selection);
    expect(after.workbook.cell(sheetId, {row: 0, col: 0})).toBeUndefined();
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
it("keeps the original paste-special draft, range labels and editing availability", async () => {
  const s = createWorkbookSession({rows: 12, cols: 12}, error => {throw error;});
  try {
    expect(getWorkbookPasteSpecialReadModel(s.snapshot())).toMatchObject({enabled: false, rangeSummary: null});
    await s.pasteText("1\n2"); s.goTo("A1:A2"); s.copySelection(); s.goTo("D4");
    const options = {mode: "formula" as const, operation: "add" as const, skipBlanks: true, transpose: true};
    const model = getWorkbookPasteSpecialReadModel(s.snapshot(), options);
    expect(model).toMatchObject({enabled: true, rangeSummary: {source: "A1:A2", target: "D4:E4"}, command: {kind: "session.pasteSpecial", options}});
    expect(model.operationOptions).toHaveLength(5);
    expect(model.operationOptions.every(option => option.enabled)).toBe(true);
    s.beginEdit(); s.setEditInput("2"); const before = s.snapshot();
    const disabled = getWorkbookPasteSpecialReadModel(before);
    expect(disabled.pasteTypeOptions).toHaveLength(5);
    expect(disabled.enabled).toBe(false); expect(disabled.pasteTypeOptions.every(option => !option.enabled)).toBe(true);
    expect(await s.execute(model.command)).toMatchObject({status: "rejected"});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history); expect(s.snapshot().editing).toEqual(before.editing);
    s.cancelEdit(); expect(getWorkbookPasteSpecialReadModel(s.snapshot()).enabled).toBe(true);
  } finally {s.dispose();}
});
it("undoing the original unrelated editor commit cancels pending Pivot totals and ignores late output", async () => {
  const host = {hold: false, cancellations: 0, releases: [] as (() => void)[]};
  const executor: PivotComputationExecutor = {execute(input, options) {
    const execution = synchronousPivotComputationExecutor.execute(input, options);
    const gate = host.hold ? new Promise<void>(resolve => host.releases.push(resolve)) : Promise.resolve();
    return {result: Promise.all([execution.result, gate]).then(([output]) => output), get allocatedCells() {return execution.allocatedCells;}, cancel() {host.cancellations++; execution.cancel();}};
  }};
  const s = createWorkbookSession({rows: 20, cols: 10, pivotComputationExecutor: executor}, error => {throw error;});
  try {
    await s.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30");
    await s.execute({kind: "sheet.create", name: "Report"});
    const definition = {rowFieldIds: ["region"], columnFieldIds: [], filters: [], grandTotalMode: "rowsAndColumns" as const, measures: [{id: "units", sourceFieldId: "units", caption: "Sum of Units", summarizeBy: "sum" as const}, {id: "sales", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum" as const}]};
    expect(await s.execute({kind: "pivot.create", sheetId: "sheet-2", name: "Report", anchor: {row: 0, col: 0}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["region", "units", "sales"], refreshPolicy: "onSourceChange"}, definition})).toMatchObject({status: "committed"});
    await s.selectCell(sheetId, {row: 10, col: 9}); const baseline = s.snapshot();
    s.beginEdit(); s.setEditInput("temporary"); expect(await s.commitEdit()).toMatchObject({status: "committed"});
    const edited = s.snapshot(); expect(edited.workbook.cell(sheetId, {row: 10, col: 9})?.input).toBe("temporary"); expect(edited.history.undoDepth).toBe(baseline.history.undoDepth + 1);
    host.hold = true;
    const pending = s.execute({kind: "session.patchPivotPresentation", pivotId: "pivot-1", sheetId: "sheet-2", expectedRevision: edited.workbook.revision, patch: {grandTotalMode: "off"}});
    await vi.waitFor(() => expect(host.releases).toHaveLength(1));
    expect(await s.undo()).toMatchObject({status: "committed"});
    expect(await pending).toMatchObject({status: "rejected", code: "canceled"}); expect(host.cancellations).toBe(1);
    const undone = s.snapshot(); expect(undone.workbook.document()).toEqual(baseline.workbook.document());
    host.hold = false; host.releases[0](); await Promise.resolve(); await Promise.resolve();
    expect(s.snapshot().workbook.document()).toEqual(baseline.workbook.document());
    expect(s.snapshot().history).toEqual(undone.history); expect(s.snapshot().pendingCommandCount).toBe(0);
    expect(await s.execute({kind: "session.patchPivotPresentation", pivotId: "pivot-1", sheetId: "sheet-2", expectedRevision: s.snapshot().workbook.revision, patch: {grandTotalMode: "off"}})).toMatchObject({status: "committed"});
    const changed = s.snapshot(); expect(changed.workbook.pivotEditor("pivot-1")?.report.definition.grandTotalMode).toBe("off"); expect(changed.workbook.cell(sheetId, {row: 10, col: 9})).toBeUndefined();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(baseline.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(changed.workbook.document());
  } finally {for (const release of host.releases) release(); s.dispose();}
});
