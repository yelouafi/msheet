import {expect,it,vi} from "vitest";
vi.mock("@msheet/workbook",()=>{throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import {createWorkbookSession,getWorkbookToolbarSheetViewReadModel,getWorkbookToolbarTableReadModel} from "../runtime";
it("reads combined workbook settings, frozen panes, active table and editor availability from current snapshots",async()=>{
 const s=createWorkbookSession({rows:20,cols:10},error=>{throw error;});try{
  const settings={currencySymbol:"€",dateOrderPreference:"dmy" as const,decimalSeparator:",",functionLanguage:"fr" as const,locale:"fr-FR",thousandsSeparator:" "};
  await s.execute({kind:"workbook.setSettings",settings});s.goTo("C4");
  expect(await s.execute(getWorkbookToolbarSheetViewReadModel(s.snapshot()).freeze.options[0].command)).toMatchObject({status:"committed"});
  s.goTo("A1");await s.pasteText("Name\tAmount\nNorth\t42");s.goTo("A1:B2");
  expect(await s.execute({kind:"table.create",sheetId:"sheet-1",name:"SalesData",start:{row:0,col:0},end:{row:1,col:1}})).toMatchObject({status:"committed"});
  const before=s.snapshot(),view=getWorkbookToolbarSheetViewReadModel(before),table=getWorkbookToolbarTableReadModel(before);
  expect(before.workbook.settings).toMatchObject(settings);expect(before.editing).toBeNull();expect(before.workbook.settings).not.toHaveProperty("displayLanguage");
  expect(view.freeze).toMatchObject({enabled:true,frozenColumns:2,frozenRows:3,hasFrozenPanes:true});expect(table.activeTable?.id).toBe("table-1");
  s.beginEdit();const editing=s.snapshot();expect(editing.editing).not.toBeNull();expect(getWorkbookToolbarTableReadModel(editing).activeTable).toBeNull();expect(getWorkbookToolbarSheetViewReadModel(editing).freeze.enabled).toBe(false);
  expect(editing.workbook).toBe(before.workbook);expect(editing.history).toEqual(before.history);expect(view.freeze.enabled).toBe(true);expect(table.activeTable?.id).toBe("table-1");
 }finally{s.dispose();}
});
