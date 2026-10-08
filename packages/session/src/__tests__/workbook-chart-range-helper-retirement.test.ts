import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, createWorkbookChartEditor, getWorkbookReferenceHighlightsReadModel} from "../runtime";
it("parses and formats source ranges and derives compact source-draft highlights without workbook mutation", async () => {
  const session=createWorkbookSession({rows:20,cols:10},error=>{throw error;});
  let editor: ReturnType<typeof createWorkbookChartEditor> | undefined;
  try {
    expect(await session.pasteText("Month\tRevenue\nJan\t10\nFeb\t24")).toMatchObject({status:"committed"});
    expect(await session.execute({kind:"chart.create",definition:{sheetId:"sheet-1",name:"Chart",zIndex:0,
      anchor:{cell:{row:0,col:5},offsetX:0,offsetY:0,width:300,height:200},chart:{source:{kind:"range",sheetId:"sheet-1",orientation:"rows",range:{start:{row:0,col:0},end:{row:2,col:1}}}}}})).toMatchObject({status:"committed"});
    editor=createWorkbookChartEditor(session,"object-1");
    const range=editor.commands.parseSourceRangeText("A1:B3");
    expect(range).toEqual({start:{row:0,col:0},end:{row:2,col:1}});
    expect(editor.commands.formatSourceRange(range!)).toBe("A1:B3");
    expect(editor.commands.parseSourceRangeText("A1; B1")).toBeNull();
    const before=session.snapshot();
    editor.referenceCommands.highlight({objectId:"object-1",draft:{sheetId:"sheet-1",text:"A1:B3,E1:E3",target:{kind:"source"}}});
    const model=getWorkbookReferenceHighlightsReadModel(session.snapshot());
    expect(model).toMatchObject({status:"available",refs:[
      {label:"A1:B3",sheet:"Sheet1",lineStyle:"dashed",cells:[{row:0,col:0},{row:2,col:1}]},
      {label:"E1:E3",sheet:"Sheet1",lineStyle:"dashed",cells:[{row:0,col:4},{row:2,col:4}]},
    ]});
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toBe(before.history);
  } finally {editor?.dispose();session.dispose();}
});
