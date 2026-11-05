import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookPivotAxisFilterReadModel, type WorkbookPivotAxisFilterEdit} from "../workbook-pivot-axis-filter";
async function fixture() {
  const session = createWorkbookSession({rows: 50, cols: 20}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Region\tSales\nEast\t30\nWest\t60\nNorth\t5\nSouth\t10");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 8, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 4, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [{id: "report", kind: "items", fieldId: "region", mode: "exclude", items: []}],
      measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const read = (fieldId = "region") => getWorkbookPivotAxisFilterReadModel(session.snapshot(), "pivot-1", fieldId)!;
  const edit = (edit: WorkbookPivotAxisFilterEdit, fieldId = "region") => session.execute({...read(fieldId).target!, edit});
  const visible = () => Array.from({length: 8}, (_, row) => session.snapshot().workbook.cell(sheetId, {row: row + 8, col: 5})?.value)
    .filter(value => typeof value === "string" && ["East", "West", "North", "South"].includes(value)).sort();
  return {session, read, edit, visible};
}
it("composes axis conditions and clears them without deleting the report filter", async () => {
  const {session, read, edit, visible} = await fixture(), before = session.snapshot().workbook.document();
  expect((await edit({kind: "label", operator: "contains", value: "th"})).status).toBe("committed"); expect(visible()).toEqual(["North", "South"]);
  expect((await edit({kind: "value", operator: "greaterThan", measureId: "sales", value: "8"})).status).toBe("committed"); expect(visible()).toEqual(["South"]);
  expect((await edit({kind: "rank", direction: "top", measureId: "sales", count: "1"})).status).toBe("committed"); expect(visible()).toEqual(["South"]);
  expect((await edit({kind: "clear", filterKind: "label"})).status).toBe("committed"); expect(visible()).toEqual(["West"]);
  expect((await edit({kind: "clear", filterKind: "all"})).status).toBe("committed"); expect(visible()).toHaveLength(4);
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.filters).toEqual([{id: "report", kind: "items", fieldId: "region", mode: "exclude", items: []}]);
  for (let i = 0; i < 5; i++) await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(before); expect(read().filters).toEqual([]); session.dispose();
});
it("selects axis members with stale-safe descriptors and preserves report-filter placement", async () => {
  const {session, read, visible} = await fixture(), initial = read();
  expect((await session.execute(initial.members[0]!.command!)).status).toBe("committed");
  expect(visible()).toEqual(["North", "South", "West"]); expect(read().allSelected).toBe(false); expect(read().someSelected).toBe(true);
  expect(await session.execute(initial.noneCommand!)).toMatchObject({status: "rejected", code: "staleRevision"});
  expect((await session.execute(read().noneCommand!)).status).toBe("committed"); expect(visible()).toEqual([]);
  expect((await session.execute(read().allCommand!)).status).toBe("committed"); expect(visible()).toHaveLength(4);
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.filters.filter(filter => filter.kind === "items")).toHaveLength(1);
  session.dispose();
});
it("validates numeric bounds, ranking, member positions and protection before publication", async () => {
  const {session, read, edit} = await fixture(), before = session.snapshot().workbook;
  const invalid = [{kind: "toggle", memberIndex: -1}, {kind: "toggle", memberIndex: 999}, {kind: "label", operator: "equals", value: ""},
    {kind: "label", operator: "unknown", value: "East"}, {kind: "value", operator: "between", measureId: "sales", value: "20", secondValue: "10"},
    {kind: "value", operator: "equals", measureId: "missing", value: "10"}, {kind: "rank", direction: "top", measureId: "sales", count: "1.5"},
    {kind: "rank", direction: "bottom", measureId: "sales", count: "0"}];
  for (const input of invalid) {expect((await edit(input as WorkbookPivotAxisFilterEdit)).status).toBe("rejected"); expect(session.snapshot().workbook).toBe(before);}
  const target = read().target!;
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, pivotTables: false}}});
  expect(read().target).toBeNull();
  expect((await session.execute({...target, expectedRevision: session.snapshot().workbook.revision, edit: {kind: "none"}})).status).toBe("rejected");
  session.dispose();
});
it("edits an imported grouped axis filter through its effective field identity", async () => {
  const {session, read, edit} = await fixture(), definition = session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition;
  expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition,
    manualGroupings: [{fieldId: "region", fieldName: "Grouped region", groups: [{id: "north", name: "Northern", items: ["East", "West"]}]}],
    filters: [...definition.filters, {id: "existing-axis", kind: "axisItems", fieldId: "region", mode: "exclude", items: ["East"]}],
  }}]})).status).toBe("committed");
  const fieldId = "region:manual-group", model = read(fieldId);
  expect(model.members.find(member => member.label === "Northern")?.selected).toBe(false);
  expect((await session.execute(model.members.find(member => member.label === "Northern")!.command!)).status).toBe("committed");
  expect(session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition.filters.find(filter => filter.id === "existing-axis")).toMatchObject({fieldId, kind: "axisItems", items: []});
  expect((await edit({kind: "label", operator: "equals", value: "Northern"}, fieldId)).status).toBe("committed");
  expect(read(fieldId).label).toEqual({operator: "equals", value: "Northern"});
  const document = session.snapshot().workbook.document();
  const loaded = loadWorkbookSession(document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") {
    expect(loaded.session.snapshot().workbook.document()).toEqual(document);
    expect(getWorkbookPivotAxisFilterReadModel(loaded.session.snapshot(), "pivot-1", fieldId)!.label.value).toBe("Northern");
    loaded.session.dispose();
  }
  session.dispose();
});
it("parses localized numeric conditions and reads them back without changing separators", async () => {
  const {session, read, edit, visible} = await fixture();
  expect((await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: " "}})).status).toBe("committed");
  expect((await edit({kind: "value", operator: "between", measureId: "sales", value: "10,5", secondValue: "60,1"})).status).toBe("committed");
  expect(visible()).toEqual(["East", "West"]);
  expect(read().value).toEqual({operator: "between", measureId: "sales", value: "10,5", secondValue: "60,1"});
  expect((await edit({kind: "rank", direction: "bottom", measureId: "sales", count: "1"})).status).toBe("committed");
  expect(visible()).toEqual(["East"]);
  const before = session.snapshot().workbook;
  expect((await edit({kind: "value", operator: "between", measureId: "sales", value: "10,5", secondValue: "invalid"})).status).toBe("rejected");
  expect(session.snapshot().workbook).toBe(before);
  session.dispose();
});
it("L2b1 leaves pivot filter typed input grouping strict",async()=>{
 const {session,edit,read}=await fixture();
 try {
  expect(await session.execute({kind:"workbook.setSettings",settings:{locale:"fr-FR",decimalSeparator:",",thousandsSeparator:"."}})).toMatchObject({status:"committed"});
  const before=session.snapshot().workbook;
  expect(await edit({kind:"value",operator:"greaterThan",measureId:"sales",value:"1.2345"})).toMatchObject({status:"rejected"});
  expect(session.snapshot().workbook).toBe(before);
  expect(read().filters).toEqual([]);
  expect(await edit({kind:"value",operator:"greaterThan",measureId:"sales",value:"1.234"})).toMatchObject({status:"committed"});
  expect(read().value).toEqual({operator:"greaterThan",measureId:"sales",value:"1234",secondValue:""});
  expect(read().filters).toHaveLength(1);
 }finally{session.dispose();}
});
