import {expect,it} from "vitest";
import {createWorkbookSession,createWorkbookProtectionCommand} from "@msheet/session/runtime";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as permissions} from "@msheet/core/protection";
import {WorkbookInteractionController} from "../index";
it.each(["cell","formulaBar"]as const)("enforces protection through %s editor commits and grid entry",async surface=>{
 const s=createWorkbookSession({rows:12,cols:8},()=>{}),c=new WorkbookInteractionController(s,()=>{}),sheetId="sheet-1";
 try{
  await s.pasteText("10\t=A1*2");s.goTo("A1");await s.formatSelection({locked:false});await s.execute(createWorkbookProtectionCommand(s.snapshot(),{kind:"protect",permissions}));
  await c.handleGridKey({key:"5"});expect(s.snapshot().editing?.input).toBe("5");expect(await c.handleEditorKey({key:"Enter"},surface)).toMatchObject({status:"committed"});
  expect(s.snapshot().workbook.cell(sheetId,{row:0,col:1})?.value).toEqual({kind:"number",value:10});s.goTo("B1");const before=s.snapshot();
  await c.dispatch({kind:"beginEdit",input:"=99"});expect(await c.handleEditorKey({key:"Enter"},surface)).toMatchObject({status:"rejected",code:"worksheetProtected"});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);await c.handleEditorKey({key:"Escape"},surface);
  expect(s.snapshot().workbook.cell(sheetId,{row:0,col:1})?.input).toBe("=A1*2");
 }finally{c.dispose();s.dispose();}
});
