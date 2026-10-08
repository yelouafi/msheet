import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, getWorkbookPivotReportFilterHeaders, getWorkbookPivotReportFilterMenu} from "../runtime";
const sourceReads = vi.hoisted(() => vi.fn());
vi.mock("../../../workbook-runtime/src/features/pivot-source", async importOriginal => {
  const actual = await importOriginal<typeof import("../../../workbook-runtime/src/features/pivot-source")>();
  return {...actual, preparePivotSource: (...args: Parameters<typeof actual.preparePivotSource>) => {sourceReads(); return actual.preparePivotSource(...args);}};
});
async function fixture() {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    expect(await s.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30\nEast\t4\t40")).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 2}}]});
    await s.clearHistory();
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    return s;
  } catch (error) {s.dispose(); throw error;}
}
it("retains original report filter members, totals, immutable targets and exact history", async () => {
  const s = await fixture();
  try {
    const editor = getWorkbookPivotEditorReadModel(s.snapshot())!, region = editor.fields[0];
    expect(await s.execute(region.addCommands.find(option => option.area === "filters")!.command!)).toMatchObject({status: "committed"});
    const filterId = getWorkbookPivotEditorReadModel(s.snapshot())!.areas.find(area => area.area === "filters")!.items[0].id;
    const read = () => getWorkbookPivotReportFilterMenu(s.snapshot(), editor.pivotId, filterId)!;
    const header = () => getWorkbookPivotReportFilterHeaders(s.snapshot(), {start: {row: 0, col: 0}, end: {row: 19, col: 9}});
    const result = () => s.snapshot().workbook.document().results.pivots[editor.pivotId].result;
    const initial = read(), before = s.snapshot();
    expect(initial).toMatchObject({fieldName: "Region", allSelected: true, members: [{label: "East", count: 2, selected: true}, {label: "West", count: 1, selected: true}]});
    expect(getWorkbookPivotReportFilterMenu(before, editor.pivotId, "missing-filter")).toBeNull();
    expect(Reflect.set(initial.target!, "filterId", "mutated")).toBe(false);
    expect(read().target?.filterId).toBe(filterId);
    const east = initial.members.findIndex(member => member.label === "East");
    expect(await s.execute({...initial.target!, edit: {kind: "members", memberIndices: [east]}})).toMatchObject({status: "committed"});
    const selected = s.snapshot();
    expect(read().filter).toMatchObject({mode: "include", items: ["East"]});
    expect(read().members.map(member => member.selected)).toEqual([true, false]);
    expect(result().includedRecordCount).toBe(2);
    expect(s.snapshot().workbook.cell(editor.sheetId, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 60});
    sourceReads.mockClear();
    expect(header()).toMatchObject([{pivotId: editor.pivotId, filterId, fieldId: region.id, label: "Region", filtered: true}]);
    expect(sourceReads).not.toHaveBeenCalled();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(result().includedRecordCount).toBe(3);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(selected.workbook.document()); expect(result().includedRecordCount).toBe(2);
    expect(await s.execute(read().allCommand!)).toMatchObject({status: "committed"});
    expect(result().includedRecordCount).toBe(3); expect(header()[0].filtered).toBe(false);
    const cleared = s.snapshot();
    expect(await s.execute({...read().target!, edit: {kind: "members", memberIndices: [99]}})).toMatchObject({status: "rejected", code: "invalidPivotFilter"});
    expect(s.snapshot().workbook).toBe(cleared.workbook); expect(s.snapshot().history).toEqual(cleared.history);
    // Current product deliberately supports selecting none, including staged
    // Apply from the report-filter popup, unlike the legacy empty-selection guard.
    expect(await s.execute({...read().target!, edit: {kind: "members", memberIndices: []}})).toMatchObject({status: "committed"});
    const none = s.snapshot();
    expect(result().includedRecordCount).toBe(0); expect(read().someSelected).toBe(false);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(cleared.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(none.workbook.document());
    expect(initial.members.every(member => member.selected)).toBe(true);
  } finally {s.dispose();}
});
