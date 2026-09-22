import {expect,it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPivotEditorReadModel} from "../workbook-pivot-editor";
import {getWorkbookPivotSelectionReadModel} from "../workbook-pivot-selection";
async function fixture(rows=40,cols=20,anchor={row:10,col:5}) {
  const session=createWorkbookSession({rows,cols},error=>{throw error;});
  await session.pasteText("Region\tCity\tSales\nEast\tBoston\t20\nEast\tCambridge\t10\nWest\tMiami\t30");
  await session.execute({kind:"pivot.create",name:"Report",sheetId:"sheet-1",anchor,
    source:{kind:"range",sheetId:"sheet-1",range:{start:{row:0,col:0},end:{row:3,col:2}},fieldIds:["region","city","sales"],refreshPolicy:"manual"},
    definition:{rowFieldIds:["region","city"],columnFieldIds:[],filters:[],measures:[{id:"sales",sourceFieldId:"sales",caption:"Sales",summarizeBy:"sum"}]}});
  await session.selectCell('sheet-1',anchor);return session;
}
it("selects semantic values and labels without changing workbook history or retained sources",async()=>{
  const session=await fixture(),model=getWorkbookPivotSelectionReadModel(session.snapshot())!;
  const before=session.snapshot(), command=model.options.find(option=>option.target==='values')!.command;
  expect((await session.execute(command)).status).toBe('unchanged');
  expect(session.snapshot().selection).toEqual({activeCell:{row:11,col:7},ranges:[{start:{row:11,col:7},end:{row:14,col:7}}]});
  expect(session.snapshot().history).toEqual(before.history);expect(session.snapshot().workbook).toBe(before.workbook);
  const editor=getWorkbookPivotEditorReadModel(session.snapshot())!;
  await session.execute(editor.presentation.reportLayout.options.find(option=>option.layout==='compact')!.command!);
  expect((await session.execute(command)).status).toBe('rejected');
  await session.selectCell('sheet-1',{row:12,col:6});
  const next=getWorkbookPivotSelectionReadModel(session.snapshot())!;
  const compact=session.snapshot();
  await session.execute(next.options.find(option=>option.target==='values')!.command);
  expect(session.snapshot().selection).toEqual({activeCell:{row:12,col:6},ranges:[{start:{row:12,col:6},end:{row:13,col:6}},{start:{row:15,col:6},end:{row:16,col:6}}]});
  await session.execute(next.options.find(option=>option.target==='labels')!.command);
  expect(session.snapshot().selection.ranges).toEqual(compact.workbook.pivotSelectionRanges('pivot-1','labels'));
  expect(session.snapshot().workbook).toBe(compact.workbook);expect(session.snapshot().history).toEqual(compact.history);
  session.dispose();
});
it("rejects stale, forged, editing and navigated-away selection commands",async()=>{
  const session=await fixture(), command=getWorkbookPivotSelectionReadModel(session.snapshot())!.options[0].command;
  const before=session.snapshot();
  for(const invalid of [{...command,pivotId:'__proto__'},{...command,target:'bogus'},{...command,sheetId:'missing'}]) {
    expect((await session.execute(invalid as typeof command)).status).toBe('rejected');expect(session.snapshot()).toBe(before);
  }
  session.beginEdit('draft');expect(getWorkbookPivotSelectionReadModel(session.snapshot())).toBeNull();
  expect((await session.execute(command)).status).toBe('rejected');expect(session.snapshot().editing?.input).toBe('draft');session.cancelEdit();
  await session.selectCell('sheet-1',{row:8,col:0});const outside=session.snapshot();
  expect((await session.execute(command)).status).toBe('rejected');expect(session.snapshot()).toBe(outside);session.dispose();
});
it.each([{rows:40,cols:20,anchor:{row:10,col:5},expected:'F17'},
  {rows:15,cols:20,anchor:{row:10,col:5},expected:'J11'},
  {rows:15,cols:8,anchor:{row:10,col:5},expected:''}])("suggests duplication below, beside, or requires a destination when neither fits: $expected",async({rows,cols,anchor,expected})=>{
  const session=await fixture(rows,cols,anchor),model=getWorkbookPivotEditorReadModel(session.snapshot())!;
  expect(model.placement.anchor).toBe('F11');expect(model.duplicateAnchor).toBe(expected);
  expect(model.duplicateTarget).not.toBeNull();session.dispose();
});

it("preserves an active cell inside the requested region and falls back when outside", async () => {
  const session = await fixture();
  await session.selectCell("sheet-1", {row: 13, col: 7});
  const model = getWorkbookPivotSelectionReadModel(session.snapshot())!;
  const before = session.snapshot();
  await session.execute(model.options.find(option => option.target === "values")!.command);
  expect(session.snapshot().selection.activeCell).toEqual({row: 13, col: 7});
  await session.execute(model.options.find(option => option.target === "labels")!.command);
  expect(session.snapshot().selection.activeCell).toEqual(session.snapshot().selection.ranges[0].start);
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toEqual(before.history);
  session.dispose();
});
