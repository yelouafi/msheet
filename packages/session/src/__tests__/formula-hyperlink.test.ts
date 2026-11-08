import {expect,it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookSession} from "../runtime";
import {getWorkbookHyperlinkDestination,getWorkbookHyperlinkReadModel} from "../workbook-hyperlink";
const sheetId='sheet-1',cell={row:0,col:1};
it("restores exact formula-link destinations and source-aware commands through history",async()=>{
 const session=createWorkbookSession({rows:20,cols:10,formulaFunctionPacks:FORMULA_FUNCTION_PACKS},error=>{throw error;});
 try{
  const write=async(row:number,col:number,input:string)=>expect((await session.execute({kind:'cells.write',sheetId,writes:[{row,col,input}]})).status).toBe('committed');
  const destination=()=>getWorkbookHyperlinkDestination(session.snapshot(),{sheetId,cell});
  await write(0,0,'https://example.test/one');await write(1,0,'TRUE');await write(0,1,'=IF(A2,LET(x,HYPERLINK(A1,"Same"),x),"Same")');
  session.select(sheetId,{activeCell:cell,ranges:[{start:cell,end:cell}]});
  expect(destination()).toEqual({ok:true,kind:'external',url:'https://example.test/one'});
  expect(getWorkbookHyperlinkReadModel(session.snapshot())).toMatchObject({enabled:false,command:null});
  expect(getWorkbookHyperlinkReadModel(session.snapshot()).removeCommand).toBeUndefined();
  const menu=await session.prepareContextMenu(sheetId,{kind:'cell',...cell});expect(menu.status).toBe('ready');
  if(menu.status!=='ready')throw Error('Expected cell menu');
  const links=menu.readModel.sections.find(section=>section.id==='hyperlink')!.items;
  expect(links).toHaveLength(3);expect(links.find(item=>item.id==='hyperlink.open')).toMatchObject({enabled:true});
  expect(links.find(item=>item.id==='hyperlink.edit')).toMatchObject({enabled:false});expect(links.find(item=>item.id==='hyperlink.remove')).toMatchObject({enabled:false});
  const before=session.snapshot().workbook.document();await write(0,0,'https://example.test/two');const after=session.snapshot().workbook.document();
  expect(destination()).toEqual({ok:true,kind:'external',url:'https://example.test/two'});
  await session.undo();expect(session.snapshot().workbook.document()).toEqual(before);expect(destination()).toMatchObject({url:'https://example.test/one'});
  await session.redo();expect(session.snapshot().workbook.document()).toEqual(after);expect(destination()).toMatchObject({url:'https://example.test/two'});
  await write(1,0,'FALSE');expect(destination()).toEqual({ok:false,code:'noHyperlink'});
  await session.undo();expect(destination()).toMatchObject({url:'https://example.test/two'});
  await write(0,1,'Same');expect(destination()).toEqual({ok:false,code:'noHyperlink'});
  await session.undo();expect(destination()).toMatchObject({url:'https://example.test/two'});
  await write(0,1,'');expect(destination()).toEqual({ok:false,code:'noHyperlink'});
  await session.undo();expect(destination()).toMatchObject({url:'https://example.test/two'});
  await session.redo();expect(destination()).toEqual({ok:false,code:'noHyperlink'});
 }finally{session.dispose();}
});
it("reuses internal reference navigation, rejects unsupported schemes and retains intentional manual fallback",async()=>{
 const session=createWorkbookSession({rows:20,cols:10,formulaFunctionPacks:FORMULA_FUNCTION_PACKS},error=>{throw error;});
 try{
  const write=async(input:string)=>expect((await session.execute({kind:'cells.write',sheetId,writes:[{...cell,input}]})).status).toBe('committed');
  const destination=()=>getWorkbookHyperlinkDestination(session.snapshot(),{sheetId,cell});
  await write('=HYPERLINK("#C4:D5","Go")');expect(destination()).toMatchObject({ok:true,kind:'internal',sheetId,selection:{activeCell:{row:3,col:2},ranges:[{start:{row:3,col:2},end:{row:4,col:3}}]}});
  expect((await session.execute({kind:'name.setRange',name:'Place',sheetId,start:{row:6,col:4}})).status).toBe('committed');
  await write('=HYPERLINK("#Place","Go")');expect(destination()).toMatchObject({ok:true,kind:'internal',selection:{activeCell:{row:6,col:4}}});
  for(const target of ['javascript:alert(1)','data:text/html,hello','file:///tmp/a','\\\\server\\path','mailto:user@example.test','https://example.test/ bad']){
   await write(`=HYPERLINK("${target}","Same")`);expect(destination()).toEqual({ok:false,code:'unsafeProtocol'});
   expect(session.snapshot().workbook.cell(sheetId,cell)?.value).toBe('Same');
  }
  expect((await session.execute({kind:'cells.annotate',sheetId,writes:[{...cell,hyperlink:{kind:'external',target:'https://example.test/manual'}}]})).status).toBe('committed');
  await write('=HYPERLINK("https://example.test/formula","Same")');expect(destination()).toMatchObject({url:'https://example.test/formula'});
  await write('=1+2');expect(destination()).toMatchObject({url:'https://example.test/manual'});
 }finally{session.dispose();}
});


it.each(["formula", "stored"] as const)("preserves whole-column intent in an internal %s hyperlink destination", async origin => {
 const session = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
 try {
  expect((await session.execute(origin === "formula"
    ? {kind: "cells.write", sheetId, writes: [{...cell, input: '=HYPERLINK("#Sheet1!C:C","Go")'}]}
    : {kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: {kind: "namedRange", name: "Sheet1!C:C"}}]})).status).toBe("committed");
  const destination = getWorkbookHyperlinkDestination(session.snapshot(), {sheetId, cell});
  expect(destination).toEqual({ok: true, kind: "internal", sheetId, selection: {activeCell: {row: 0, col: 2},
    ranges: [{start: {row: 0, col: 2}, end: {row: 19, col: 2}, whole: "columns"}]}});
  if (!destination.ok || destination.kind !== "internal") throw Error("Expected an internal destination");
  session.select(destination.sheetId, destination.selection);
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 2}, end: {row: 19, col: 2}, whole: "columns"}]);
 } finally {session.dispose();}
});
