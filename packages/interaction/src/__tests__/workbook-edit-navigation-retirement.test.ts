import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "../workbook-interaction";
it.each([false,true])("commits grid editing with movement and exact history (table Tab=%s)",async table=>{
  const session=createWorkbookSession({rows:20,cols:10},error=>{throw error;});
  const controller=new WorkbookInteractionController(session,error=>{throw error;});
  try {
    if(table){
      await session.pasteText("Product\tQty\nTea\t2");
      expect(await session.execute({kind:"table.create",sheetId:"sheet-1",name:"SalesData",start:{row:0,col:0},end:{row:1,col:1}})).toMatchObject({status:"committed"});
      session.goTo("B2");
    }
    const before=session.snapshot();
    await controller.handleGridKey({key:"Enter"});
    expect(session.snapshot().editing?.cell).toEqual(table?{row:1,col:1}:{row:0,col:0});
    await controller.dispatch({kind:"editInput",input:table?"3":"42"});
    await controller.handleEditorKey({key:table?"Tab":"Enter"},"cell");
    const after=session.snapshot();
    expect(after.editing).toBeNull();
    expect(after.workbook.cell("sheet-1",table?{row:1,col:1}:{row:0,col:0})?.value).toEqual({kind:"number",value:table?3:42});
    expect(after.selection.activeCell).toEqual(table?{row:2,col:0}:{row:1,col:0});
    if(table)expect(after.workbook.tables["table-1"].range).toEqual({start:{row:0,col:0},end:{row:2,col:1}});
    expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
    await controller.dispatch({kind:"undo"});expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().selection).toEqual(before.selection);
    await controller.dispatch({kind:"redo"});expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(session.snapshot().selection).toEqual(after.selection);
  }finally{controller.dispose();session.dispose();}
});
