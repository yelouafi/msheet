import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, createWorkbookChartEditor} from "../runtime";
it("restores title, source orientation, type and series color through exact editor history", async () => {
  const session = createWorkbookSession({rows:20,cols:10},error=>{throw error;});
  let editor: ReturnType<typeof createWorkbookChartEditor> | undefined;
  try {
    expect(await session.pasteText("Month\tRevenue\nJan\t10")).toMatchObject({status:"committed"});
    expect(await session.execute({kind:"chart.create",definition:{sheetId:"sheet-1",name:"Chart 1",zIndex:0,
      anchor:{cell:{row:0,col:4},offsetX:0,offsetY:0,width:320,height:200},
      chart:{type:"column",source:{kind:"range",sheetId:"sheet-1",orientation:"columns",range:{start:{row:0,col:0},end:{row:1,col:1}}}},
    }})).toMatchObject({status:"committed"});
    editor = createWorkbookChartEditor(session,"object-1");
    const commands = editor.commands;
    for (const edit of [
      {apply:()=>commands.setTitle("object-1","Revenue Trend"), expected:{title:"Revenue Trend"}},
      {apply:()=>commands.setSourceOrientation("object-1","rows"), expected:{sourceOrientation:"rows"}},
      {apply:()=>commands.setType("object-1","line"), expected:{chartType:"line"}},
      {apply:()=>commands.setSeriesColor("object-1",0,"#123456"), expected:{series:[{color:"#123456"}]}},
    ]) {
      const before=session.snapshot(), beforeRead=editor.read();
      expect(await edit.apply()).toBe(true);
      const after=session.snapshot();
      expect(editor.read()).toMatchObject(edit.expected);
      expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
      await session.undo();
      expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(editor.read()).toEqual(beforeRead);
      await session.redo();
      expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
      expect(editor.read()).toMatchObject(edit.expected);
      await session.undo();
      expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(editor.read()).toEqual(beforeRead);
    }
  } finally {editor?.dispose();session.dispose();}
});
