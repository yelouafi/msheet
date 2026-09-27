import {beforeEach,afterEach,expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
import {getCellBorderStyle} from "@msheet/core/borders";
import type {CellCoord} from "@msheet/core/types";
let session:ReturnType<typeof createWorkbookSession>;
beforeEach(()=>{session=createWorkbookSession({rows:20,cols:10},error=>{throw error;});});
afterEach(()=>session.dispose());
const selectRange=(start:CellCoord,end:CellCoord)=>session.select("sheet-1",{activeCell:start,ranges:[{start,end}]});
const selectCell=(cell:CellCoord)=>selectRange(cell,cell);
const borderStyle=(row:number,col:number,side:"top"|"right"|"bottom"|"left")=>getCellBorderStyle(session.snapshot().workbook.sheet("sheet-1").borderEdges,row,col,side);
async function paste(mode:"formats"|"all"){
 const before=session.snapshot();
 expect(await (mode==="all"?session.pasteClipboard():session.pasteSpecial({mode,operation:"none",transpose:false,skipBlanks:false}))).toMatchObject({status:"committed"});
 const after=session.snapshot();expect(after.history.undoDepth).toBe(before.history.undoDepth+1);expect(after.clipboard).toBe(before.clipboard);
 await session.undo();expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
 await session.redo();expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
}


  it("pastes formats and border configuration without replacing content", async () => {
    const sheetId = "sheet-1";
    await session.execute({kind:"cells.write",sheetId,writes:[{row:0,col:0,input:"Source"}]});
    await session.execute({kind:"cells.write",sheetId,writes:[{row:0,col:1,input:"Format"}]});
    selectRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    await session.formatSelection({ bold: true, bgColor: "#ffee88" });
    await session.applyBorderPreset("all");
    expect(session.copySelection().status).toBe("copied");

    await session.execute({kind:"cells.write",sheetId,writes:[{row:3,col:3,input:"Keep"}]});
    await session.execute({kind:"cells.write",sheetId,writes:[{row:3,col:4,input:"Text"}]});
    selectRange({ row: 3, col: 3 }, { row: 3, col: 4 });
    await session.formatSelection({ italic: true, textColor: "#123456" });
    await session.applyBorderPreset("outer");

    selectCell({ row: 3, col: 3 });
    await paste("formats");

    expect(session.snapshot().workbook.cell(sheetId,{row:3,col:3})?.input).toBe("Keep");
    expect(session.snapshot().workbook.cell(sheetId,{row:3,col:4})?.input).toBe("Text");
    expect(session.snapshot().workbook.cell(sheetId,{row:3,col:3})?.format).toMatchObject({
      bold: true,
      bgColor: "#ffee88",
    });
    expect(session.snapshot().workbook.cell(sheetId,{row:3,col:3})?.format?.italic).toBeUndefined();
    expect(session.snapshot().workbook.cell(sheetId,{row:3,col:3})?.format?.textColor).toBeUndefined();
    expect(borderStyle( 3, 3, "top")).toMatchObject({
      color: "#111827",
      width: 1,
    });
    expect(borderStyle( 3, 4, "right")).toMatchObject({
      color: "#111827",
      width: 1,
    });
  });


  it("copies and pastes owner-specific seam borders without flattening them", async () => {
    selectCell({ row: 0, col: 0 });
    await session.applyBorderPreset("right");

    session.setBorderStyle({color:"#ff0000"});
    session.setBorderStyle({width:3});
    selectCell({ row: 0, col: 1 });
    await session.applyBorderPreset("left");

    selectRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    expect(session.copySelection().status).toBe("copied");

    selectCell({ row: 2, col: 2 });
    await paste("all");

    expect(borderStyle( 2, 2, "right")).toMatchObject({
      color: "#111827",
      width: 1,
      lineStyle: "solid",
    });
    expect(borderStyle( 2, 3, "left")).toMatchObject({
      color: "#ff0000",
      width: 3,
      lineStyle: "solid",
    });
  });
