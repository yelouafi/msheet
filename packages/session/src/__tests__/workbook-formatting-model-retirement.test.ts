import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookToolbarFormattingReadModel,getWorkbookToolbarBordersReadModel} from "../runtime";
import {buildCurrencyDisplayFormat,DISPLAY_FORMAT_PERCENT} from "@msheet/formula/display-format";

type Session=ReturnType<typeof createWorkbookSession>;
async function commit(s:Session,command:Parameters<Session["execute"]>[0]){
 s.copySelection();const before=s.snapshot(),observed:boolean[]=[];
 const off=s.subscribe(snapshot=>{if(snapshot.workbook!==before.workbook)observed.push(snapshot.clipboardOverlayVisible);});
 expect(await s.execute(command)).toMatchObject({status:"committed"});off();const after=s.snapshot();
 expect(observed).toEqual([false]);expect(after.clipboard).toBe(before.clipboard);expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
 await s.undo();expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
 await s.redo();expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
}
it("derives original French formatting, border, custom-color and text-style state",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  await s.execute({kind:"workbook.setSettings",settings:{currencySymbol:"€",dateOrderPreference:"dmy",decimalSeparator:",",functionLanguage:"fr",locale:"fr-FR",thousandsSeparator:" "}});
  await s.execute({kind:"workbook.rememberColor",color:"#ABCDEF"});await s.pasteText("42");
  const format={displayFormat:"#,##0.00",fontFamily:"Georgia, serif",fontSize:18,textColor:"#123456",wrapStyle:"wrap" as const};
  await s.formatSelection(format);s.setBorderStyle({color:"#445566",width:3,lineStyle:"dashed"});await s.applyBorderPreset("outer");
  const model=getWorkbookToolbarFormattingReadModel(s.snapshot()),border=getWorkbookToolbarBordersReadModel(s.snapshot());
  expect(border).toMatchObject({hasSelectionBorders:true,style:{color:"#445566",width:3,lineStyle:"dashed"}});
  expect(model).toMatchObject({activeCellLabel:"A1",currencySymbol:"€",currentDisplayFormat:"#,##0.00",currentFontSize:18,currentWrapStyle:"wrap",dateOrderPreference:"dmy",locale:"fr-FR",resolvedCurrencySymbol:"€",activeCellFormat:format,numberFormatSettings:{locale:"fr-FR",functionLanguage:"fr",currencySymbol:"€",dateOrderPreference:"dmy",decimalSeparator:",",thousandsSeparator:" "}});
  expect(s.snapshot().workbook.document().customColors).toEqual(["#abcdef"]);
  expect(model.displayFormatShortcuts).toEqual([
   {id:"currency",enabled:true,active:false,command:{kind:"session.formatSelection",format:{displayFormat:buildCurrencyDisplayFormat("€")}}},
   {id:"percent",enabled:true,active:false,command:{kind:"session.formatSelection",format:{displayFormat:DISPLAY_FORMAT_PERCENT}}},
   {id:"decreaseDecimalPlaces",enabled:true,active:false,command:{kind:"session.stepDecimalPlaces",delta:-1}},
   {id:"increaseDecimalPlaces",enabled:true,active:false,command:{kind:"session.stepDecimalPlaces",delta:1}},
  ]);
  expect(model.textStyles).toEqual(["bold","italic","underline","strikethrough"].map(style=>({style,active:false,enabled:true,command:{kind:"session.toggleTextStyle",style}})));
  await commit(s,model.textStyles[0].command);expect(getWorkbookToolbarFormattingReadModel(s.snapshot()).activeCellFormat?.bold).toBe(true);expect(model.textStyles[0].active).toBe(false);
 }finally{s.dispose();}
});
it("dispatches original currency, percent and decimal shortcuts with exact history",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  await s.execute({kind:"workbook.setSettings",settings:{currencySymbol:"€",locale:"fr-FR"}});
  const model=getWorkbookToolbarFormattingReadModel(s.snapshot());
  for(const [id,expected] of [["currency",buildCurrencyDisplayFormat("€")],["percent",DISPLAY_FORMAT_PERCENT],["increaseDecimalPlaces","0.000%"]]){
   await commit(s,model.displayFormatShortcuts.find(o=>o.id===id)!.command);
   const after=getWorkbookToolbarFormattingReadModel(s.snapshot());expect(after.currentDisplayFormat).toBe(expected);
   if(id!=="increaseDecimalPlaces")expect(after.displayFormatShortcuts.find(o=>o.id===id)!.active).toBe(true);
  }
  const before=s.snapshot();
  for(const command of [{kind:"session.stepDecimalPlaces",delta:0},{kind:"session.formatSelection",format:{displayFormat:12}}])expect(await s.execute(command as never)).toMatchObject({status:"rejected"});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});
it("sets original font and color values and clears font size explicitly",async()=>{
 const s=createWorkbookSession({},error=>{throw error;});try{
  for(const format of [{textColor:"#123456"},{bgColor:"#abcdef"},{fontFamily:"Georgia, serif"},{fontSize:18}])await commit(s,{kind:"session.formatSelection",format});
  expect(getWorkbookToolbarFormattingReadModel(s.snapshot()).activeCellFormat).toMatchObject({textColor:"#123456",bgColor:"#abcdef",fontFamily:"Georgia, serif",fontSize:18});
  await commit(s,{kind:"session.formatSelection",format:{fontSize:null}});
  expect(getWorkbookToolbarFormattingReadModel(s.snapshot()).activeCellFormat?.fontSize).toBeUndefined();
  const before=s.snapshot();for(const format of [{fontSize:"18"},{textColor:123}])expect(await s.execute({kind:"session.formatSelection",format} as never)).toMatchObject({status:"rejected"});
  expect(s.snapshot().workbook).toBe(before.workbook);expect(s.snapshot().history).toEqual(before.history);
 }finally{s.dispose();}
});
