import {beforeEach,afterEach,expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
import {getCellBorderStyle,type BorderPreset} from "@msheet/core/borders";
import type {CellCoord} from "@msheet/core/types";
let session:ReturnType<typeof createWorkbookSession>;
beforeEach(()=>{session=createWorkbookSession({rows:20,cols:10},error=>{throw error;});});
afterEach(()=>session.dispose());
const selectRange=(start:CellCoord,end:CellCoord)=>session.select("sheet-1",{activeCell:start,ranges:[{start,end}]});
const selectCell=(cell:CellCoord)=>selectRange(cell,cell);
const borderStyle=(row:number,col:number,side:"top"|"right"|"bottom"|"left")=>getCellBorderStyle(session.snapshot().workbook.sheet("sheet-1").borderEdges,row,col,side);
async function applyPreset(preset:BorderPreset){
 session.copySelection();const before=session.snapshot(),observed:boolean[]=[];
 const off=session.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)observed.push(snapshot.clipboardOverlayVisible);});
 expect(await session.applyBorderPreset(preset)).toMatchObject({status:"committed"});off();const after=session.snapshot();
 expect(observed).toEqual([false]);expect(after.clipboard).toBe(before.clipboard);expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
 await session.undo();expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
 await session.redo();expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
 expect(session.snapshot().borderStyle).toEqual(before.borderStyle);
}
  it("applies border presets across the current selection", async () => {
    selectRange({ row: 0, col: 0 }, { row: 1, col: 1 });

    await applyPreset("outer");

    expect(borderStyle( 0, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 0, 0, "left")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 0, 1, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 0, 1, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 1, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 1, 0, "left")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 1, 1, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 1, 1, "right")).toMatchObject({ color: "#111827", width: 1 });

    await applyPreset("inner");

    expect(borderStyle( 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 1, 1, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 1, 1, "left")).toMatchObject({ color: "#111827", width: 1 });
  });

  it("applies inner horizontal and vertical border presets independently", async () => {
    selectRange({ row: 0, col: 0 }, { row: 1, col: 1 });

    await applyPreset("horizontal");

    expect(borderStyle( 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 0, 1, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 1, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 1, 1, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 0, 0, "top")).toBeUndefined();
    expect(borderStyle( 1, 1, "bottom")).toBeUndefined();

    await applyPreset("vertical");

    expect(borderStyle( 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 1, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 0, 1, "left")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 1, 1, "left")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 0, 0, "left")).toBeUndefined();
    expect(borderStyle( 1, 1, "right")).toBeUndefined();
  });

  it("applies border presets independently across disjoint ranges", async () => {
    selectRange({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.select("sheet-1", {activeCell:{row:0,col:2}, ranges:[...session.snapshot().selection.ranges,{start:{row:0,col:2},end:{row:0,col:2}}]});

    await applyPreset("outer");

    expect(borderStyle( 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 0, 2, "left")).toMatchObject({ color: "#111827", width: 1 });
  });

  it("keeps border color and stroke as pending state for future applications", async () => {
    session.setBorderStyle({color:"#ff0000"});
    session.setBorderStyle({width:3});
    selectCell({ row: 0, col: 0 });
    await applyPreset("all");

    expect(session.snapshot().borderStyle.color).toBe("#ff0000");
    expect(session.snapshot().borderStyle.width).toBe(3);
    expect(session.snapshot().borderStyle.lineStyle).toBe("solid");
    expect(borderStyle( 0, 0, "top")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(borderStyle( 0, 0, "right")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(borderStyle( 0, 0, "bottom")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(borderStyle( 0, 0, "left")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });

    selectCell({ row: 0, col: 1 });
    await applyPreset("left");

    expect(borderStyle( 0, 1, "left")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
    expect(borderStyle( 0, 0, "right")).toMatchObject({ color: "#ff0000", width: 3, lineStyle: "solid" });
  });

  it("applies dashed border strokes from pending session state", async () => {
    session.setBorderStyle({color:"#ff0000"});
    session.setBorderStyle({lineStyle:"dashed"});
    selectCell({ row: 0, col: 0 });

    await applyPreset("all");

    expect(session.snapshot().borderStyle.lineStyle).toBe("dashed");
    expect(borderStyle( 0, 0, "top")).toMatchObject({ color: "#ff0000", width: 1, lineStyle: "dashed" });
    expect(borderStyle( 0, 0, "right")).toMatchObject({ color: "#ff0000", width: 1, lineStyle: "dashed" });
    expect(borderStyle( 0, 0, "bottom")).toMatchObject({ color: "#ff0000", width: 1, lineStyle: "dashed" });
    expect(borderStyle( 0, 0, "left")).toMatchObject({ color: "#ff0000", width: 1, lineStyle: "dashed" });
  });

  it("keeps inner border styles when outside borders are restyled later", async () => {
    selectRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    await applyPreset("all");
    session.setBorderStyle({color:"#ff0000"});
    session.setBorderStyle({width:3});
    await applyPreset("outer");

    expect(borderStyle( 0, 0, "top")).toMatchObject({ color: "#ff0000", width: 3 });
    expect(borderStyle( 0, 0, "left")).toMatchObject({ color: "#ff0000", width: 3 });
    expect(borderStyle( 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
  });

  it("keeps shared seam contributions separate for each side", async () => {
    selectCell({ row: 0, col: 0 });
    await applyPreset("right");

    session.setBorderStyle({color:"#ff0000"});
    session.setBorderStyle({width:3});
    selectCell({ row: 0, col: 1 });
    await applyPreset("left");

    expect(borderStyle( 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 0, 1, "left")).toMatchObject({ color: "#ff0000", width: 3 });
  });

  it("clears borders through history-aware border commands", async () => {
    selectRange({ row: 0, col: 0 }, { row: 0, col: 1 });

    await applyPreset("all");
    expect(borderStyle( 0, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 0, 0, "right")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 0, 0, "bottom")).toMatchObject({ color: "#111827", width: 1 });
    expect(borderStyle( 0, 0, "left")).toMatchObject({ color: "#111827", width: 1 });

    await applyPreset("none");
    expect(borderStyle( 0, 0, "top")).toBeUndefined();
    expect(borderStyle( 0, 0, "right")).toBeUndefined();
    expect(borderStyle( 0, 0, "bottom")).toBeUndefined();
    expect(borderStyle( 0, 0, "left")).toBeUndefined();

    await session.undo();
    expect(borderStyle( 0, 0, "top")).toMatchObject({ color: "#111827", width: 1 });
  });
