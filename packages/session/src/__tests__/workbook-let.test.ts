import {expect,it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookSession} from "../runtime";
it("restores exact LET source and dependent results through undo/redo",async()=>{
  const session=createWorkbookSession({rows:12,cols:8,formulaFunctionPacks:FORMULA_FUNCTION_PACKS},error=>{throw error;}),sheetId="sheet-1";
  try{
    expect((await session.execute({kind:"cells.write",sheetId,writes:[{row:0,col:0,input:"2"},{row:0,col:1,input:"=LET(x,A1,x*3)"},{row:0,col:2,input:"=B1+1"}]})).status).toBe("committed");
    const before=session.snapshot().workbook.document();
    expect((await session.execute({kind:"cells.write",sheetId,writes:[{row:0,col:0,input:"5"}]})).status).toBe("committed");
    const after=session.snapshot().workbook.document();
    expect(session.snapshot().workbook.cell(sheetId,{row:0,col:2})?.value).toEqual({kind:"number",value:16});
    await session.undo();expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().workbook.cell(sheetId,{row:0,col:1})?.value).toEqual({kind:"number",value:6});
    await session.redo();expect(session.snapshot().workbook.document()).toEqual(after);
  }finally{session.dispose();}
});
