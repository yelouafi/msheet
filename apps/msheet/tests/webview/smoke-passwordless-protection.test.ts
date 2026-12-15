import {RuntimeWorkbookXlsxAdapter} from "@msheet/workbook-xlsx/runtime";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {expect,test} from "bun:test";
import {mkdir,readdir,rm} from "node:fs/promises";
import {resolve} from "node:path";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {nativeWorkbookBrowser} from "./native-browser";
import {waitForLazySurfaces} from "./workbook-test-controls";

test("compiled passwordless template: inputs, enforcement, history, native/XLSX and continued editing",async()=>{
 const output=resolve(import.meta.dir,"../../../../.tmp/protection/browser"),downloads=resolve(output,"downloads");
 await mkdir(output,{recursive:true});await rm(downloads,{recursive:true,force:true});await mkdir(downloads);
 // Preserve every native clipboard flavor; never overwrite a newer user copy.
 const source=(await Bun.file(resolve(import.meta.dir,"fixtures/system-clipboard.swift")).text())
  .replace('let belongsToTest = board.string(forType: .string)?.hasPrefix(marker) == true','let belongsToTest = board.changeCount == saved.changeCount')
  .replace('marker + "\\t5\\t=B9+4"','"80\\t90"')
  .replace('if operation == "save" {',`if operation == "claim" {
    var saved = try PropertyListDecoder().decode(SavedClipboard.self, from: Data(contentsOf: location))
    saved.changeCount = board.changeCount
    try PropertyListEncoder().encode(saved).write(to: location, options: .atomic)
    exit(0)
  }
  if operation == "save" {`);
 await Bun.write(resolve(output,"clipboard.swift"),source);
 const compile=Bun.spawn(["swiftc",resolve(output,"clipboard.swift"),"-o",resolve(output,"clipboard-helper")],{stdout:"ignore",stderr:"pipe"});expect(await compile.exited).toBe(0);
 const clipboard=async(operation:string)=>{const p=Bun.spawn([resolve(output,"clipboard-helper"),operation,resolve(output,"original.plist"),"protection"],{stdout:"ignore",stderr:"pipe"});expect(await p.exited).toBe(0);};
 await clipboard("save");const server=await startCompiledWorkbookServer();
 await using view=new Bun.WebView({width:1100,height:800,dataStore:"ephemeral",backend:{type:"chrome",url:false}});
 try{
  const ui=await nativeWorkbookBrowser(view,server.origin);await view.cdp("Browser.setDownloadBehavior",{behavior:"allow",downloadPath:downloads});await view.cdp("Browser.grantPermissions",{origin:server.origin,permissions:["clipboardReadWrite","clipboardSanitizedWrite"]});
  const chord=async(key:string,command:string)=>{await view.cdp("Input.dispatchKeyEvent",{type:"keyDown",key,code:`Key${key.toUpperCase()}`,modifiers:4,windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0),commands:[command]});await view.cdp("Input.dispatchKeyEvent",{type:"keyUp",key,code:`Key${key.toUpperCase()}`,modifiers:4,windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0)});};
  const type=async(selector:string,text:string)=>{await view.click(selector);await chord("a","SelectAll");await view.type(text);};
  const edit=async(cell:string,text:string)=>{await ui.goTo(cell);await type(ui.formula,text);await view.press("Enter");await ui.saved();};
  const finder=async(id:string,query:string,keyboard=false)=>{
   if(keyboard)await view.press("/",{modifiers:["Alt"]});else await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
   await ui.wait(`document.activeElement?.getAttribute('data-testid')`,"command-finder-input");await view.type(query);
   await ui.wait(`!!document.querySelector('[role="option"][data-command-id="${id}"]:not(:disabled)')`);
   if(keyboard)await view.press("Enter");else{await view.evaluate(`document.querySelector('[role="option"][data-command-id="${id}"]').scrollIntoView({block:'nearest'})`);await view.click(`[role="option"][data-command-id="${id}"]`);}
   await waitForLazySurfaces(view);
  };
  const button=async(label:string)=>{await waitForLazySurfaces(view);const point=await view.evaluate(`(()=>{const e=Array.from(document.querySelectorAll('[role="dialog"] button')).find(e=>e.textContent.trim()===${JSON.stringify(label)});if(!e)throw Error('Missing '+${JSON.stringify(label)});const r=e.getBoundingClientRect();return{x:r.left+r.width/2,y:r.top+r.height/2}})()`)as{x:number;y:number};await view.click(point.x,point.y);};
  const label=async(text:string)=>{const p=await view.evaluate(`(()=>{const e=Array.from(document.querySelectorAll('[data-testid="protection-dialog"] label')).find(e=>e.textContent.trim()===${JSON.stringify(text)});const r=e.getBoundingClientRect();return{x:r.left+8,y:r.top+r.height/2}})()`)as{x:number;y:number};await view.click(p.x,p.y);};
  const closed=async()=>{await ui.wait(`!!document.querySelector('[data-testid="protection-dialog"]')`,false);await ui.wait(`document.activeElement?.getAttribute('data-testid')`,"workbook-grid");await ui.saved();};
  const document=()=>ui.document();
  const checkTotal=async(expected:number)=>{const d=await document(),loaded=loadWorkbookRuntime(d,{formulaFunctionPacks:FORMULA_FUNCTION_PACKS},error=>{throw error;});expect(loaded.status).toBe("loaded");if(loaded.status!=="loaded")throw Error(loaded.message);try{expect(loaded.runtime.snapshot().cell(d.sheetOrder[0],{row:1,col:1})?.value).toEqual({kind:"number",value:expected});}finally{loaded.runtime.dispose();}};
  const sheet=async()=>{const d=await document();return d.sheets[d.sheetOrder[0]];};
  const cell=async(row:number,col:number)=>(await sheet()).cells.find(c=>c.row===row&&c.col===col)?.data;
  const protectedState=async(expected:boolean)=>expect(!!(await sheet()).protection).toBe(expected);
  const rejectEdit=async(formulaBar=false)=>{
   await ui.goTo("B2");const before=await document();
   if(formulaBar)await type(ui.formula,"=99");else await view.press("9");await view.press("Enter");
   await ui.wait(`!!document.querySelector('[role="alert"]')`);await view.press("Escape");await ui.wait(`document.activeElement?.getAttribute('data-testid')`,"workbook-grid");expect(await document()).toEqual(before);
  };
  await edit("A1","Input");await edit("B1","Total");await edit("A2","10");await edit("B2","=A2*2");
  await ui.goTo("A2");await finder("cell-locking","cell locking",true);expect(await view.evaluate(`document.querySelector('[data-testid="protection-lock-state"]').textContent`)).toContain("Locked");
  await label("Unlocked");await button("Apply cell locking");await closed();expect((await cell(1,0))?.format?.locked).toBe(false);
  await view.press("z",{modifiers:["Meta"]});await ui.saved();expect((await cell(1,0))?.format?.locked).toBeUndefined();await view.press("z",{modifiers:["Meta","Shift"]});await ui.saved();expect((await cell(1,0))?.format?.locked).toBe(false);
  await ui.goTo("A2");await finder("cell-locking","cell locking");await label("Unlocked");await view.press("Tab",{modifiers:["Shift"]});await ui.wait(`document.activeElement?.getAttribute('data-testid')`,"protection-apply");await button("Cancel");await closed();
  await ui.goTo("B2");await finder("note.add","add note");await type('[data-testid="note-input"]',"Budget formula");await button("Save note");await ui.wait(`!!document.querySelector('[data-testid="note-dialog"]')`,false);await ui.saved();
  await ui.goTo("A2:B2");await finder("cell-locking","cell locking");expect(await view.evaluate(`document.querySelector('[data-testid="protection-lock-state"]').textContent`)).toContain("Mixed");await view.press("Tab",{modifiers:["Shift"]});await ui.wait(`document.activeElement?.getAttribute('type')`,"radio");await view.press("Tab",{modifiers:["Shift"]});await ui.wait(`document.activeElement?.hasAttribute('data-protection-initial')`);await Bun.write(resolve(output,"mixed.png"),await view.screenshot({format:"png"}));await button("Cancel");await closed();
  const beforeProtect=await document();await finder("protect-sheet","protect sheet");await label("Format cells");await button("Cancel");await closed();expect(await document()).toEqual(beforeProtect);
  await finder("protect-sheet","protect sheet",true);await label("Format rows");await Bun.write(resolve(output,"protect.png"),await view.screenshot({format:"png"}));await button("Protect sheet");await closed();await protectedState(true);
  await view.press("z",{modifiers:["Meta"]});await ui.saved();await protectedState(false);await view.press("z",{modifiers:["Meta","Shift"]});await ui.saved();await protectedState(true);
  await ui.goTo("A2");await view.press("1");await view.type("2");await view.press("Enter");await ui.saved();expect((await cell(1,0))?.content).toMatchObject({kind:"literal",value:{kind:"number",value:12}});
  await checkTotal(24);await ui.goTo("B2");await ui.value("=A2*2");await rejectEdit();await rejectEdit(true);
  await ui.goTo("A2");const beforePaste=await document();await clipboard("write-external");await clipboard("claim");await finder("paste","paste");await ui.wait(`!!document.querySelector('[role="alert"]')`);expect(await document()).toEqual(beforePaste);
  await ui.goTo("A2:B2");await finder("fill-right","fill right");await ui.wait(`!!document.querySelector('[role="alert"]')`);expect(await document()).toEqual(beforePaste);
  await finder("clear-content","clear content");await ui.wait(`!!document.querySelector('[role="alert"]')`);expect(await document()).toEqual(beforePaste);
  await ui.goTo("B2");await finder("note.view","view note");expect(await view.evaluate(`document.querySelector('[data-testid="note-text"]').textContent`)).toBe("Budget formula");expect(await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="note-dialog"] button')).some(e=>e.textContent==='Edit note')`)).toBe(false);await button("Close");await ui.wait(`!!document.querySelector('[data-testid="note-dialog"]')`,false);
  await view.cdp("Emulation.setDeviceMetricsOverride",{width:700,height:650,deviceScaleFactor:1,mobile:false});await finder("unprotect-sheet","unprotect sheet",true);
  expect(await view.evaluate(`document.querySelector('[data-testid="protection-dialog"]').getBoundingClientRect().right<=innerWidth`)).toBe(true);await Bun.write(resolve(output,"narrow-protected.png"),await view.screenshot({format:"png"}));await button("Unprotect sheet");await closed();
  await edit("B2","=A2*3");await finder("protect-sheet","protect sheet");await label("Format cells");await label("Edit objects and notes");await button("Protect sheet");await closed();
  await finder("note.edit","edit note");await type('[data-testid="note-input"]',"Budget formula revised");await button("Save note");await ui.wait(`!!document.querySelector('[data-testid="note-dialog"]')`,false);await ui.saved();
  await ui.goTo("A2");await finder("format-bold","bold");await ui.saved();expect((await cell(1,0))?.format?.bold).toBe(true);await rejectEdit();
  await checkTotal(36);const exported=await document();
  for(const [extension,id,query]of[["msheet","file-save-copy","save copy"],["xlsx","file-download-xlsx","download xlsx"]]){
   await finder(id,query);const deadline=Date.now()+8000;while(!(await readdir(downloads)).some(f=>f.endsWith("."+extension))&&Date.now()<deadline)await Bun.sleep(50);expect((await readdir(downloads)).filter(f=>f.endsWith("."+extension))).toHaveLength(1);
  }
  for(const extension of["msheet","xlsx"]){
   const file=(await readdir(downloads)).find(f=>f.endsWith("."+extension))!,previous=await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
   const {root}=await view.cdp("DOM.getDocument"),{nodeId}=await view.cdp("DOM.querySelector",{nodeId:root.nodeId,selector:'[data-testid="workbook-open-file"]'});await view.cdp("DOM.setFileInputFiles",{nodeId,files:[resolve(downloads,file)]});
   await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId!==${JSON.stringify(previous)}`);await ui.saved();await protectedState(true);
   if(extension==="msheet")expect(await document()).toEqual(exported);
   expect((await cell(1,0))?.format?.locked).toBe(false);expect((await cell(1,1))?.note?.text).toBe("Budget formula revised");await edit("A2","14");await checkTotal(42);await rejectEdit();
   await ui.goTo("B2");await ui.value("=A2*3");await finder("unprotect-sheet","unprotect sheet");await button("Unprotect sheet");await closed();await edit("B2","=A2*4");await ui.value("=A2*4");await checkTotal(56);
  }
  await Bun.write(resolve(output,"continued.png"),await view.screenshot({format:"png"}));
  // Synthetic imported verifier exercises preservation/status, not password verification.
  const id=exported.sheetOrder[0],old=exported.sheets[id],policy={permissions:{...old.protection!.permissions,autoFilter:true,selectLockedCells:false,editScenarios:true},verifier:{kind:"legacy" as const,hash:"ABCD"},editableRanges:[{name:"Imported Inputs",ranges:[{start:{row:1,col:0},end:{row:1,col:0}}],access:{kind:"open" as const}}]};
  const fixture={...exported,sheets:{...exported.sheets,[id]:{...old,protection:policy}}},bytes=(await new RuntimeWorkbookXlsxAdapter({formulaFunctionPacks:FORMULA_FUNCTION_PACKS}).export(fixture)).bytes;
  const fixturePath=resolve(output,"verifier-import.xlsx");await Bun.write(fixturePath,bytes);
  const previous=await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`),{root}=await view.cdp("DOM.getDocument"),{nodeId}=await view.cdp("DOM.querySelector",{nodeId:root.nodeId,selector:'[data-testid="workbook-open-file"]'});
  await view.cdp("DOM.setFileInputFiles",{nodeId,files:[fixturePath]});await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId!==${JSON.stringify(previous)}`);await ui.saved();
  const imported=await document();expect((await sheet()).protection).toEqual(policy);await finder("unprotect-sheet","unprotect sheet",true);
  expect(await view.evaluate(`document.querySelector('[data-testid="protection-apply"]').disabled`)).toBe(true);expect(await view.evaluate(`document.querySelector('[data-testid="protection-status"]').textContent`)).toContain("Password verification is not supported");
  await Bun.write(resolve(output,"verifier.png"),await view.screenshot({format:"png"}));await button("Cancel");await closed();expect(await document()).toEqual(imported);
  await view.cdp("Emulation.setUserAgentOverride",{userAgent:await view.evaluate("navigator.userAgent"),acceptLanguage:"fr-FR,fr"});await view.navigate(server.origin);await ui.wait(`!!document.querySelector('[data-testid="workbook-grid"]')`);await finder("unprotect-sheet","ôter la protection",true);
  await Bun.write(resolve(output,"french.png"),await view.screenshot({format:"png"}));await button("Annuler");await ui.wait(`!!document.querySelector('[data-testid="protection-dialog"]')`,false);

 }catch(error){await Bun.write(resolve(output,"failure.png"),await view.screenshot({format:"png"}));throw error;}
 finally{server.server.stop(true);await clipboard("restore");await rm(resolve(output,"original.plist"),{force:true});}
},90000);
