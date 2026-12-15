import {expect,it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime,loadWorkbookRuntime} from "../index";
const sheetId='sheet-1',options={rows:20,cols:10,formulaFunctionPacks:FORMULA_FUNCTION_PACKS};
it("publishes current targets with identical labels and clears replaced formula results",async()=>{
 const runtime=createWorkbookRuntime(options,error=>{throw error;});
 try{
  const write=async(row:number,col:number,input:string)=>expect((await runtime.execute({kind:'cells.write',sheetId,writes:[{row,col,input}]})).status).toBe('committed');
  const cell=(row:number,col:number)=>runtime.snapshot().cell(sheetId,{row,col});
  await write(0,0,'https://example.test/one');await write(0,1,'=IF(A2,LET(x,HYPERLINK(A1,"Same"),x),"Same")');await write(1,0,'TRUE');
  await write(0,2,'=B1&"!"');await write(0,3,'=LEN(B1)');
  expect(cell(0,1)).toMatchObject({value:'Same',formulaHyperlinkTarget:'https://example.test/one'});
  const captured=runtime.snapshot();await write(0,0,'https://example.test/two');
  expect(cell(0,1)).toMatchObject({value:'Same',formulaHyperlinkTarget:'https://example.test/two'});
  expect(captured.cell(sheetId,{row:0,col:1})?.formulaHyperlinkTarget).toBe('https://example.test/one');
  expect(cell(0,2)?.value).toBe('Same!');expect(cell(0,3)?.value).toEqual({kind:'number',value:4});
  await write(1,0,'FALSE');expect(cell(0,1)?.value).toBe('Same');expect(cell(0,1)?.formulaHyperlinkTarget).toBeUndefined();
  await write(0,1,'=HYPERLINK(A1,"Same")&"!"');expect(cell(0,1)?.formulaHyperlinkTarget).toBe('https://example.test/two!');
  await write(0,1,'=HYPERLINK(A1,1/0)');expect(cell(0,1)?.formulaHyperlinkTarget).toBeUndefined();
  await write(0,1,'=HYPERLINK(A1,"Same")');await write(0,1,'Same');expect(cell(0,1)?.formulaHyperlinkTarget).toBeUndefined();
  await write(0,1,'=HYPERLINK(A1,"Same")');await write(0,1,'');expect(cell(0,1)?.formulaHyperlinkTarget).toBeUndefined();
 }finally{runtime.dispose();}
});
it("preserves per-cell targets through spill changes, obstruction, fill and strict native replay",async()=>{
 const runtime=createWorkbookRuntime(options,error=>{throw error;});
 try{
  const write=async(input:string)=>expect((await runtime.execute({kind:'cells.write',sheetId,writes:[{row:0,col:1,input}]})).status).toBe('committed');
  const target=(col:number)=>runtime.snapshot().cell(sheetId,{row:0,col})?.formulaHyperlinkTarget;
  await write('=HYPERLINK({"https://example.test/a","https://example.test/b"},{"A","B"})');
  expect(target(1)).toBe('https://example.test/a');expect(target(2)).toBe('https://example.test/b');
  await write('=IF({TRUE,FALSE},HYPERLINK("https://example.test/a",{"A","B"}),"B")');
  expect(target(1)).toBe('https://example.test/a');expect(target(2)).toBeUndefined();
  await write('=HYPERLINK("https://example.test/a","A")');expect(target(2)).toBeUndefined();
  expect((await runtime.execute({kind:'cells.write',sheetId,writes:[{row:0,col:2,input:'Block'}]})).status).toBe('committed');
  await write('=HYPERLINK("https://example.test/a",{"A","B"})');
  expect(runtime.snapshot().cell(sheetId,{row:0,col:1})?.value).toMatchObject({kind:'error',type:'#SPILL!'});expect(target(1)).toBeUndefined();expect(target(2)).toBeUndefined();
  expect((await runtime.execute({kind:'cells.write',sheetId,writes:[{row:0,col:0,input:'https://example.test/one'},{row:1,col:0,input:'https://example.test/two'}]})).status).toBe('committed');
  await write('=HYPERLINK(A1,"Same")');
  expect((await runtime.execute({kind:'range.fill',sheetId,range:{start:{row:0,col:1},end:{row:1,col:1}},options:{kind:'copy',direction:'down'}})).status).toBe('committed');
  expect(runtime.snapshot().cell(sheetId,{row:1,col:1})).toMatchObject({input:'=HYPERLINK(A2,"Same")',formulaHyperlinkTarget:'https://example.test/two'});
  const document=runtime.snapshot().document(),restored=loadWorkbookRuntime(document,options,error=>{throw error;});
  expect(restored.status).toBe('loaded');if(restored.status!=='loaded')throw Error(restored.message);
  try{expect(restored.runtime.snapshot().document()).toEqual(document);expect(restored.runtime.snapshot().cell(sheetId,{row:1,col:1})?.formulaHyperlinkTarget).toBe('https://example.test/two');}finally{restored.runtime.dispose();}
 }finally{runtime.dispose();}
});

it("caches a LET outcome once, preserves evaluation context and ignores an unused link branch",async()=>{
 const targets=['https://example.test/first','https://example.test/second'];
 const runtime=createWorkbookRuntime({...options,formulaFunctionPacks:[...FORMULA_FUNCTION_PACKS,{functions:[{id:'capturetarget',canonicalName:'CAPTURETARGET',category:'test',impl:(_args,ctx)=>{
  expect(ctx.currentSheet).toBe('Sheet1');expect(ctx.currentCell).toEqual({row:0,col:0});ctx.resources?.step?.();return targets.shift()!;
 }}]}]},error=>{throw error;});
 try{
  expect((await runtime.execute({kind:'cells.write',sheetId,writes:[{row:0,col:0,input:'=LET(x,HYPERLINK(CAPTURETARGET(),"Same"),IF(x="Same",x,x))'},{row:1,col:0,input:'=IF(FALSE,HYPERLINK(CAPTURETARGET(),"Same"),"Same")'}]})).status).toBe('committed');
  expect(targets).toEqual(['https://example.test/second']);
  expect(runtime.snapshot().cell(sheetId,{row:0,col:0})).toMatchObject({value:'Same',formulaHyperlinkTarget:'https://example.test/first'});
  expect(runtime.snapshot().cell(sheetId,{row:1,col:0})?.formulaHyperlinkTarget).toBeUndefined();
 }finally{runtime.dispose();}
});

it("keeps right-hand concatenation and false-branch targets while clearing error-cell destinations",async()=>{
 const runtime=createWorkbookRuntime(options,error=>{throw error;});
 try{
  expect((await runtime.execute({kind:'cells.write',sheetId,writes:[
   {row:5,col:0,input:'=HYPERLINK({"https://example.test/a","https://example.test/b"},{"Same","Same"})&"!"'},
   {row:0,col:0,input:'="prefix"&HYPERLINK("https://example.test/a","Same")'},
   {row:1,col:0,input:'=IF(FALSE,"Same",HYPERLINK("https://example.test/false","Same"))'},
   {row:3,col:0,input:'=IF({#N/A,FALSE},HYPERLINK("https://example.test/true","Same"),HYPERLINK("https://example.test/false","Same"))'},
  ]})).status).toBe('committed');
  expect(runtime.snapshot().cell(sheetId,{row:5,col:0})).toMatchObject({value:'Same!',formulaHyperlinkTarget:'https://example.test/a!'});
  expect(runtime.snapshot().cell(sheetId,{row:5,col:1})).toMatchObject({value:'Same!',formulaHyperlinkTarget:'https://example.test/b!'});
  expect(runtime.snapshot().cell(sheetId,{row:0,col:0})).toMatchObject({value:'prefixSame',formulaHyperlinkTarget:'prefixhttps://example.test/a'});
  expect(runtime.snapshot().cell(sheetId,{row:1,col:0})).toMatchObject({value:'Same',formulaHyperlinkTarget:'https://example.test/false'});
  expect(runtime.snapshot().cell(sheetId,{row:3,col:0})?.value).toMatchObject({kind:'error',type:'#N/A'});
  expect(runtime.snapshot().cell(sheetId,{row:3,col:0})?.formulaHyperlinkTarget).toBeUndefined();
  expect(runtime.snapshot().cell(sheetId,{row:3,col:1})).toMatchObject({value:'Same',formulaHyperlinkTarget:'https://example.test/false'});
 }finally{runtime.dispose();}
});
