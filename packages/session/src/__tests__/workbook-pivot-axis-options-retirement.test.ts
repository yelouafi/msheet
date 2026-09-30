import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, getWorkbookPivotAxisPresentationReadModel} from "../runtime";
import type {WorkbookPivotAxisPresentationEdit} from "../workbook-pivot-axis-presentation";
async function fixture(filtered = false) {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    expect(await s.pasteText(filtered ? "Region\tChannel\tSales\nEast\tOnline\t10\nWest\tRetail\t20\nNorth\tOnline\t30" : "Region\tCity\tSales\nEast\tBoston\t20\nWest\tMiami\t30")).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: filtered ? 3 : 2, col: 2}}]});
    await s.clearHistory();
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    return s;
  } catch (error) {s.dispose(); throw error;}
}
it.each([false, true])("preserves original axis options, output and cleanup when moving fields (filtered=%s)", async filtered => {
  const s = await fixture(filtered);
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), id = initial.pivotId, sheetId = initial.sheetId;
    const regionId = initial.fields.find(field => field.name === "Region")!.id;
    const secondId = initial.fields.find(field => field.name === (filtered ? "Channel" : "City"))!.id;
    const field = (fieldId = regionId) => getWorkbookPivotAxisPresentationReadModel(s.snapshot(), id, fieldId)!;
    const value = (row: number, col: number) => s.snapshot().workbook.cell(sheetId, {row, col})?.value ?? null;
    if (filtered) {
      expect(await s.execute({kind: "pivot.setDefinitions", updates: [{pivotId: id, definition: {...initial.report.definition,
        rowFieldIds: [regionId], filters: [{id: `${id}:filter:1`, kind: "items", fieldId: secondId, mode: "include", items: ["Online"]}],
      }}]})).toMatchObject({status: "committed"});
      expect(field().showItemsWithNoData).toMatchObject({checked: false, command: {kind: "session.editPivotAxisPresentation", pivotId: id, fieldId: regionId, edit: {kind: "showItemsWithNoData", show: true}}});
      expect(value(1, 0)).toBe("East"); expect(value(2, 0)).toBe("North"); expect(value(3, 0)).toBe("Grand Total");
    } else {
      expect(field().subtotal).toMatchObject({mode: "none", options: [{mode: "none"}, {mode: "automatic"}]});
      expect(field(secondId).subtotal.mode).toBe("none");
      expect(value(3, 0)).toBe("Grand Total");
    }
    const before = s.snapshot().workbook.document();
    const command = filtered ? field().showItemsWithNoData.command! : field().subtotal.options.find(option => option.mode === "automatic")!.command!;
    if (command.kind !== "session.editPivotAxisPresentation") throw Error("Expected axis presentation command");
    expect(await s.execute(command)).toMatchObject({status: "committed"});
    if (filtered) {
      expect(read().report.definition.showItemsWithNoDataFieldIds).toEqual([regionId]);
      expect([0, 1, 2, 3].map(i => [value(i + 1, 0), value(i + 1, 1)])).toEqual([
        ["East", {kind: "number", value: 10}], ["West", null], ["North", {kind: "number", value: 30}], ["Grand Total", {kind: "number", value: 40}],
      ]);
    } else {
      expect(read().report.definition.subtotals).toEqual([{fieldId: regionId, mode: "automatic"}]);
      expect(s.snapshot().workbook.document().results.pivots[id].layout).toMatchObject({width: 3, height: 6});
      expect(value(2, 0)).toBe("East Total"); expect(value(2, 2)).toEqual({kind: "number", value: 20});
      expect(value(4, 0)).toBe("West Total"); expect(value(4, 2)).toEqual({kind: "number", value: 30});
      expect(field().subtotal.mode).toBe("automatic");
    }
    const after = s.snapshot();
    expect(await s.execute({...command, expectedRevision: after.workbook.revision})).toMatchObject({status: "unchanged"});
    expect(s.snapshot().history).toEqual(after.history);
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    await s.undo();
    expect(read().report.definition[filtered ? "showItemsWithNoDataFieldIds" : "subtotals"]).toEqual([]);
    expect(value(2, 0)).toBe(filtered ? "North" : "West");
    expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo();
    expect(value(2, 0)).toBe(filtered ? "West" : "East Total");
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    if (filtered) expect(field().showItemsWithNoData.checked).toBe(true);
    const region = read().areas.find(area => area.area === "rows")!.items.find(item => item.fieldId === regionId)!;
    expect(await s.execute(region.moveCommands.find(option => option.area === "filters")!.command!)).toMatchObject({status: "committed"});
    expect(read().report.definition[filtered ? "showItemsWithNoDataFieldIds" : "subtotals"]).toEqual([]);
    const rejectedBefore = s.snapshot();
    expect(await s.execute({...command, expectedRevision: rejectedBefore.workbook.revision})).toMatchObject({status: "rejected"});
    if (!filtered) expect(await s.execute({...command, fieldId: secondId, expectedRevision: rejectedBefore.workbook.revision,
      edit: {kind: "subtotal", mode: "sometimes"} as unknown as WorkbookPivotAxisPresentationEdit,
    })).toMatchObject({status: "rejected", code: "invalidPivotAxisPresentation"});
    expect(s.snapshot().workbook).toBe(rejectedBefore.workbook);
    expect(s.snapshot().history).toEqual(rejectedBefore.history);
  } finally {s.dispose();}
});
