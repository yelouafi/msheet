import {expect,it,vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {drawCellNoteIndicator} from "../sheet-canvas-cell-paint";
import type {GridCanvasContext2D} from "../canvas";

it("projects blank and merged note markers through frozen/scrolled panes",async()=>{
  const session=createWorkbookSession({rows:30,cols:15},()=>{}),sheetId="sheet-1";
  try {
    await session.execute({kind:"cells.annotate",sheetId,writes:[{row:0,col:0,note:{author:"Ada",text:""}},{row:10,col:5,note:{author:"Ada",text:"Merged note"}}]});
    await session.execute({kind:"cells.merge",sheetId,range:{start:{row:10,col:5},end:{row:10,col:6}},mode:"all",coveredContent:"reject"});
    await session.execute({kind:"sheet.setFreeze",sheetId,rows:1,cols:1});
    const frame=createWorkbookGridFrame(session.snapshot(),{width:700,height:400,scrollLeft:300,scrollTop:120});
    const cells=frame.frame.cellPanes.flatMap(p=>p.cells),notes=cells.filter(c=>c.hasNote).sort((a,b)=>a.bounds.topLeft.row-b.bounds.topLeft.row);
    expect(notes).toHaveLength(2);expect(notes.map(c=>c.bounds.topLeft)).toEqual([{row:0,col:0},{row:10,col:5}]);
    expect(notes[0].displayValue).toBe("");expect(notes[1].rect.width).toBe(200);
    const ctx={save:vi.fn(),restore:vi.fn(),beginPath:vi.fn(),moveTo:vi.fn(),lineTo:vi.fn(),closePath:vi.fn(),fill:vi.fn()} as unknown as GridCanvasContext2D;
    drawCellNoteIndicator(ctx,notes[1],300,120);
    expect(ctx.moveTo).toHaveBeenCalledOnce();expect(ctx.lineTo).toHaveBeenCalledTimes(2);expect(ctx.fill).toHaveBeenCalledOnce();
    expect(ctx.lineTo).toHaveBeenNthCalledWith(1,400,120);
    drawCellNoteIndicator(ctx,cells.find(c=>!c.hasNote)!,300,120);expect(ctx.fill).toHaveBeenCalledOnce();
    await session.execute({kind:"cells.annotate",sheetId,writes:[{row:0,col:0,note:null}]});
    const next=createWorkbookGridFrame(session.snapshot(),{width:700,height:400,scrollLeft:300,scrollTop:120});
    expect(next.frame.cellPanes.flatMap(p=>p.cells).filter(c=>c.hasNote)).toHaveLength(1);
    expect(notes).toHaveLength(2);
  }finally{session.dispose();}
});
