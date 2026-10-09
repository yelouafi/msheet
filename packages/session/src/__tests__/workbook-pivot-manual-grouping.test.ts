import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookPivotManualGroupingReadModel, type WorkbookPivotManualGroupingEdit} from "../workbook-pivot-manual-grouping";
async function fixture() {
  const session = createWorkbookSession({rows: 45, cols: 15}, () => {});
  await session.pasteText("Region\tSales\nEast\t10\nWest\t20\nNorth\t30\nSouth\t40");
  expect((await session.execute({kind: "pivot.create", name: "Regions", sheetId: "sheet-1", anchor: {row: 8, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 4, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const read = () => getWorkbookPivotManualGroupingReadModel(session.snapshot(), "pivot-1", "region")!;
  const definition = () => session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition;
  const edit = (edit: WorkbookPivotManualGroupingEdit) => session.execute({...read().target!, edit});
  const create = (name: string, indices: number[]) => edit({kind: "create", name, fieldName: "Areas", memberIndices: indices});
  return {session, read, definition, edit, create};
}
it("creates multiple member groups, renames and ungroups with exact undo and persistence", async () => {
  const {session, read, definition, edit, create} = await fixture(), before = session.snapshot().workbook.document(), stale = read().target!;
  expect((await create("Coasts", [0, 1])).status).toBe("committed");
  expect(read().members.filter(member => member.assigned).map(member => member.label)).toEqual(["East", "West"]);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 9, col: 5})?.value).toEqual({kind: "number", value: 30});
  expect((await session.execute({...stale, edit: {kind: "create", name: "Other", fieldName: "Areas", memberIndices: [2, 3]}}))).toMatchObject({status: "rejected", code: "staleRevision"});
  expect((await create("Other", [2, 3])).status).toBe("committed");
  const ids = read().groups.map(group => group.id);
  expect((await edit({kind: "rename", fieldName: "Markets", groups: ids.map((id, index) => ({id, name: index ? "Inland" : "Coastal"}))})).status).toBe("committed");
  expect(read().groups.map(group => group.id)).toEqual(ids); expect(read().fieldName).toBe("Markets");
  const document = session.snapshot().workbook.document(), loaded = loadWorkbookSession(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status === "loaded") {expect(loaded.session.snapshot().workbook.document()).toEqual(document); loaded.session.dispose();}
  expect((await session.execute(read().groups[0]!.removeCommand!)).status).toBe("committed");
  expect(read().groups.map(group => group.id)).toEqual([ids[1]]);
  expect(read().members.filter(member => member.assigned).map(member => member.label)).toEqual(["North", "South"]);
  expect((await session.execute(read().groups[0]!.removeCommand!)).status).toBe("committed");
  expect(definition().manualGroupings).toEqual([]);
  for (let i = 0; i < 5; i++) await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("rejects duplicate membership, conflicting names and malformed group edits", async () => {
  const {session, read, edit, create} = await fixture();
  for (const [name, indices] of [["East", [2, 3]], ["Only", [0]], ["Duplicate", [0, 0]], ["Bad", [-1, 2]], ["Bad", [0, 999]], ["", [0, 1]]] as const) {
    expect((await create(name, [...indices])).status).toBe("rejected");
  }
  expect((await create("Coasts", [0, 1])).status).toBe("committed"); const before = session.snapshot().workbook;
  expect((await create("Overlap", [1, 2])).status).toBe("rejected");
  expect((await create("Coasts", [2, 3])).status).toBe("rejected");
  expect((await edit({kind: "rename", fieldName: "Areas", groups: [{id: read().groups[0]!.id, name: "North"}]})).status).toBe("rejected");
  expect((await edit({kind: "remove", groupIds: ["missing"]})).status).toBe("rejected");
  expect(session.snapshot().workbook).toBe(before);
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, pivotTables: false}}});
  expect(read().groups).toHaveLength(1);
  expect(read().target).toBeNull(); expect(read().groups.every(group => !group.removeCommand)).toBe(true); session.dispose();
});
it("retains group identity across renames and drops calculations bound to removed groups", async () => {
  const {session, read, definition, edit, create} = await fixture(); await create("Coasts", [0, 1]); await create("Other", [2, 3]);
  const {getPivotManualGroupingMemberValue} = await import("@msheet/pivot");
  const groupId = read().groups[0]!.id;
  expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition(),
    measures: [{...definition().measures[0]!, valueCalculation: {kind: "differenceFrom", baseFieldId: "region:manual-group", baseItem: {kind: "item", value: getPivotManualGroupingMemberValue(groupId)}}}],
  }}]})).status).toBe("committed");
  const calculation = definition().measures[0]!.valueCalculation;
  expect((await edit({kind: "rename", fieldName: "Markets", groups: read().groups.map(group => ({id: group.id, name: group.name + " renamed"}))})).status).toBe("committed");
  expect(definition().measures[0]!.valueCalculation).toEqual(calculation);
  const before = session.snapshot().workbook.document();
  expect((await edit({kind: "remove", groupIds: [groupId]})).status).toBe("committed");
  expect(definition().measures[0]!.valueCalculation).toBeUndefined();
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("uses retained source members despite report filtering and rejects non-axis fields", async () => {
  const {session, read, definition, create} = await fixture();
  expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition(),
    filters: [{id: "report", kind: "items", fieldId: "region", mode: "exclude", items: ["East"]}]}}]})).status).toBe("committed");
  expect(read().members.map(member => member.label)).toEqual(["East", "West", "North", "South"]);
  expect((await create("Coasts", [0, 1])).status).toBe("committed");
  expect(definition().filters.map(filter => filter.id)).toEqual(["report"]);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 9, col: 5})?.value).toEqual({kind: "number", value: 20});
  expect(getWorkbookPivotManualGroupingReadModel(session.snapshot(), "pivot-1", "sales")).toBeNull();
  session.dispose();
});

it("groups selected grid members and ungroups retained identities with exact history", async () => {
  const {getWorkbookPivotSelectedGroupingReadModel} = await import("../workbook-pivot-manual-grouping");
  const {session, definition} = await fixture();
  const select = (row: number, col: number, endRow = row, endCol = col) => session.select("sheet-1", {activeCell: {row,col}, ranges: [{start:{row,col},end:{row:endRow,col:endCol}}]});
  const read = () => getWorkbookPivotSelectedGroupingReadModel(session.snapshot());
  try {
    for (const [row,col,endRow,endCol] of [[8,4,9,4],[9,4,9,5],[9,5,10,5],[13,4,13,4]]) {
      select(row!,col!,endRow!,endCol!); expect(read()).toBeNull();
    }
    select(9,4);expect(read()?.groupCommand).toBeNull();
    select(9,4,10,4);const before=session.snapshot().workbook.document(), command=read()!.groupCommand!;
    expect(command).toMatchObject({kind:"session.editPivotManualGrouping",fieldId:"region",edit:{kind:"create",name:"Group1",fieldName:"Region Groups",memberIndices:[0,1]}});
    expect((await session.execute(command)).status).toBe("committed");
    const grouped=session.snapshot().workbook.document();expect(definition().manualGroupings[0]!.groups[0]!.items).toEqual(["East","West"]);
    expect((await session.execute(command)).status).toBe("rejected");
    select(9,4);expect(read()?.groupCommand).toBeNull();expect(read()?.ungroupCommand).toMatchObject({edit:{kind:"remove",groupIds:["region:manual-group:1"]}});
    expect((await session.execute(read()!.ungroupCommand!)).status).toBe("committed");expect(definition().manualGroupings).toEqual([]);
    await session.undo();expect(session.snapshot().workbook.document()).toEqual(grouped);
    await session.undo();expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo();expect(session.snapshot().workbook.document()).toEqual(grouped);
  } finally {session.dispose();}
});

it("does not offer selected grouping for protected reports or alias colliding group names", async () => {
  const {getWorkbookPivotSelectedGroupingReadModel} = await import("../workbook-pivot-manual-grouping");
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  const {session, create} = await fixture();
  try {
    await create("Group1", [0,1]);
    session.select("sheet-1", {activeCell:{row:10,col:4},ranges:[{start:{row:10,col:4},end:{row:11,col:4}}]});
    const command=getWorkbookPivotSelectedGroupingReadModel(session.snapshot())!.groupCommand!;
    expect(command).toMatchObject({edit:{kind:"create",name:"Group2",memberIndices:[2,3]}});
    const protection={permissions:{...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS,pivotTables:false}};
    expect((await session.execute({kind:"sheet.protect",sheetId:"sheet-1",definition:protection})).status).toBe("committed");
    const before=session.snapshot().workbook.document();
    expect(getWorkbookPivotSelectedGroupingReadModel(session.snapshot())).toMatchObject({groupCommand:null,ungroupCommand:null});
    expect((await session.execute({...command,expectedRevision:session.snapshot().workbook.revision})).status).toBe("rejected");
    expect(session.snapshot().workbook.document()).toEqual(before);
  } finally {session.dispose();}
});
