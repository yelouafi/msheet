import {expect,it,vi} from "vitest";
import type {CellFormat} from "@msheet/core/types";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,createWorkbookDataValidationEditor} from "../runtime";
const sheetId="sheet-1",origin={row:0,col:0};
const fullFormat: Required<CellFormat> = {
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      fontFamily: "Inter",
      fontSize: 14,
      textColor: "#112233",
      bgColor: "#ddeeff",
      align: "center",
      verticalAlign: "middle",
      wrapStyle: "wrap",
      indent: 2,
      displayFormat: "0.00E+00",
      displayFormatSource: "auto",
      locked: false,
      hiddenFormula: true,
      dataBar: {
        color: "#336699",
        ratio: 0.75,
        axisRatio: 0.25,
        axisColor: "#000000",
        direction: "positive",
        showValue: false,
      },
      iconSet: { iconSet: "3Arrows", iconIndex: 2, showValue: false },
    };
it.each(["content","formatting","all"] as const)("clears %s from an annotated bundle and restores exact document history",async mode=>{
 const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});try{
  const input=mode==="content"?"North":"1000.12";
  expect(await s.pasteText(input)).toMatchObject({status:"committed"});
  const personId="11111111-1111-4111-8111-111111111111";
  const commentThread={persons:[{id:personId,displayName:"Ada"}],comments:[{id:"22222222-2222-4222-8222-222222222222",personId,createdAt:"2026-08-22T00:00:00.000Z",text:"Keep this thread."}]};
  expect(await s.execute({kind:"cells.annotate",sheetId,writes:[{...origin,hyperlink:{kind:"external",target:"https://example.com/source"},note:{author:"Ada",text:"Keep this note."},commentThread}]})).toMatchObject({status:"committed"});
  if(mode==="formatting"){
   expect(await s.execute({kind:"cells.merge",sheetId,range:{start:origin,end:{row:0,col:1}},mode:"all",coveredContent:"reject"})).toMatchObject({status:"committed"});s.goTo("A1:B1");
  }
  const {dataBar,iconSet,...authoredFormat}=fullFormat;
  if(mode==="formatting"){
   const before=s.snapshot();expect(await s.formatSelection(fullFormat)).toMatchObject({status:"rejected",code:"invalidCellFormat"});expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
  }
  const format=mode==="formatting"?authoredFormat:{bold:true,bgColor:"#ff00ff"};
  expect(await s.formatSelection(format)).toMatchObject({status:"committed"});
  await s.applyBorderPreset("all");
  expect(await s.execute({kind:"conditionalFormat.create",sheetId,definition:{ranges:s.snapshot().selection.ranges,condition:{type:"cellValue",operator:"greaterThan",value:mode==="content"?0:500},format:{textColor:"#0b8043"}}})).toMatchObject({status:"committed"});
  if(mode==="formatting"){
   for(const condition of [{type:"dataBar" as const,color:dataBar.color,axisColor:dataBar.axisColor,showValue:false},{type:"iconSet" as const,iconSet:iconSet.iconSet,showValue:false,thresholds:[{type:"percent" as const,value:33},{type:"percent" as const,value:67}] as const}])
    expect(await s.execute({kind:"conditionalFormat.create",sheetId,definition:{ranges:s.snapshot().selection.ranges,condition,format:{}}})).toMatchObject({status:"committed"});
  }
  await createWorkbookDataValidationEditor(s).dispatchCommand({kind:"applyListRule",values:[input],allowBlank:mode==="content",invalidBehavior:"reject"});
  const before=s.snapshot(),beforeSheet=before.workbook.sheet(sheetId),beforeCell=before.workbook.cell(sheetId,origin)!;
  expect(beforeCell.format).toEqual(format);expect(beforeCell.note).toBeDefined();expect(beforeCell.commentThread).toEqual(commentThread);expect(beforeCell.hyperlink).toBeDefined();
  expect(beforeSheet.conditionalFormats).toHaveLength(mode==="formatting"?3:1);expect(beforeSheet.dataValidationRules).toHaveLength(1);expect(Object.keys(beforeSheet.borderEdges).length).toBeGreaterThan(0);
  let publications=0;const off=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)publications++;});
  expect(await s.clearSelection(mode)).toMatchObject({status:"committed"});off();const after=s.snapshot(),sheet=after.workbook.sheet(sheetId),cell=after.workbook.cell(sheetId,origin);
  expect(publications).toBe(1);expect(after.workbook.revision).toBe(before.workbook.revision+1);expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  if(mode==="formatting"){
   const {format:ignored,...preserved}=beforeCell;void ignored;
   expect(cell).toEqual(preserved);expect(sheet.merges).toEqual(beforeSheet.merges);expect(sheet.dataValidationRules).toEqual(beforeSheet.dataValidationRules);
  }else if(mode==="all"){
   expect(cell).toBeUndefined();expect(sheet.dataValidationRules??[]).toHaveLength(0);
  }else{
   expect(cell).toMatchObject({input:"",value:null,format});expect(cell?.note).toEqual(beforeCell.note);expect(cell?.commentThread).toEqual(beforeCell.commentThread);expect(cell?.hyperlink).toEqual(beforeCell.hyperlink);
   expect(sheet.borderEdges).toEqual(beforeSheet.borderEdges);expect(sheet.conditionalFormats).toEqual(beforeSheet.conditionalFormats);expect(sheet.dataValidationRules).toEqual(beforeSheet.dataValidationRules);
  }
  if(mode!=="content"){expect(sheet.borderEdges).toEqual({});expect(sheet.conditionalFormats??[]).toHaveLength(0);}
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
 }finally{s.dispose();}
});
it("clears the original two-cell numeric selection with exact undo and redo",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  await s.pasteText("10\t20");s.goTo("A1:B1");const before=s.snapshot();
  expect(await s.clearSelection("content")).toMatchObject({status:"committed"});const after=s.snapshot();
  for(const col of [0,1])expect(after.workbook.cell(sheetId,{row:0,col})).toBeUndefined();
  expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
  await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
 }finally{s.dispose();}
});
