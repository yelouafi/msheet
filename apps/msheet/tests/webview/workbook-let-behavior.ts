import {expect} from "bun:test";
import {mkdtemp,rm} from "node:fs/promises";
import {tmpdir} from "node:os";
import {join} from "node:path";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {nativeWorkbookBrowser} from "./native-browser";

/** Author through native browser input; observe persisted formulas/results. */
export async function exerciseLet(view:Bun.WebView,origin:string) {
  const directory=await mkdtemp(join(tmpdir(),"msheet-let-"));
  try{
    const ui=await nativeWorkbookBrowser(view,origin);
    await view.cdp("Browser.setDownloadBehavior",{behavior:"allow",downloadPath:directory});
    const edit=async(reference:string,input:string)=>{
      await ui.goTo(reference); await view.click(ui.formula);
      await view.cdp("Input.dispatchKeyEvent",{type:"keyDown",key:"a",code:"KeyA",modifiers:4,windowsVirtualKeyCode:65,commands:["SelectAll"]});
      await view.cdp("Input.dispatchKeyEvent",{type:"keyUp",key:"a",code:"KeyA",modifiers:4,windowsVirtualKeyCode:65});
      await view.type(input); await view.press("Enter");
      await ui.goTo(reference); await ui.value(input); await ui.saved();
    };
    const cell=async(row:number,col:number)=>{
      const document=await ui.document(),loaded=loadWorkbookRuntime(document,{formulaFunctionPacks:FORMULA_FUNCTION_PACKS},error=>{throw error;});
      expect(loaded.status).toBe("loaded");if(loaded.status!=="loaded")throw Error(loaded.message);
      try{return JSON.parse(JSON.stringify(loaded.runtime.snapshot().cell(document.sheetOrder[0]!,{row,col})));}finally{loaded.runtime.dispose();}
    };
    await edit("A1","2");await edit("A2","4");await edit("A3","6");
    await edit("B1","=LET(x,A1,x*3)");await edit("D1","=B1+1");
    expect(await cell(0,1)).toMatchObject({input:"=LET(x,A1,x*3)",value:{kind:"number",value:6}});
    const before=await ui.document();await edit("A1","5");
    expect(await cell(0,1)).toMatchObject({value:{kind:"number",value:15}});
    expect(await cell(0,3)).toMatchObject({value:{kind:"number",value:16}});
    const after=await ui.document();
    await view.press("z",{modifiers:["Meta"]});await ui.saved();expect(await ui.document()).toEqual(before);
    await view.press("z",{modifiers:["Meta","Shift"]});await ui.saved();expect(await ui.document()).toEqual(after);
    await ui.goTo("B1:B3");await view.press("d",{modifiers:["Control"]});await ui.saved();
    expect(await cell(2,1)).toMatchObject({input:"=LET(x,A3,x*3)",value:{kind:"number",value:18}});
    const clipboard=async(key:string,command:string)=>{
      await view.cdp("Input.dispatchKeyEvent",{type:"keyDown",key,code:`Key${key.toUpperCase()}`,modifiers:4,windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0),commands:[command]});
      await view.cdp("Input.dispatchKeyEvent",{type:"keyUp",key,code:`Key${key.toUpperCase()}`,modifiers:4,windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0)});
    };
    await ui.goTo("B1");await clipboard("c","Copy");await ui.goTo("B4");await clipboard("v","Paste");await ui.saved();
    await ui.goTo("B4");await ui.value("=LET(x,A4,x*3)");
    expect(await cell(3,1)).toMatchObject({input:"=LET(x,A4,x*3)",value:{kind:"number",value:0}});
    await view.press("Escape");await edit("F1","=LET(x,{1,2;3,4},x+x)");
    expect(await cell(1,6)).toMatchObject({value:{kind:"number",value:8}});
    await edit("H1","=LET(f,LAMBDA(x,x+1),f(3))");
    await edit("H2","=LET(x,2,x*3)");
    expect(await cell(0,7)).toMatchObject({value:{kind:"number",value:4}});
    expect(await cell(1,7)).toMatchObject({value:{kind:"number",value:6}});
    const expected=(await ui.document()).sheets;
    const download=async(name:string)=>{
      const path=join(directory,name),deadline=Date.now()+8000;
      do{if(await Bun.file(path).exists())return path;await Bun.sleep(50);}while(Date.now()<deadline);
      throw Error(`Missing download ${name}`);
    };
    const open=async(path:string)=>{
      const beforeId=await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
      const {root}=await view.cdp("DOM.getDocument");
      const {nodeId}=await view.cdp("DOM.querySelector",{nodeId:root.nodeId,selector:'[data-testid="workbook-open-file"]'});
      await view.cdp("DOM.setFileInputFiles",{nodeId,files:[path]});
      await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId !== ${JSON.stringify(beforeId)} && !!document.querySelector('[data-testid="workbook-grid"]')`);
      await ui.goTo("B1");await ui.value("=LET(x,A1,x*3)");await ui.saved();
      expect(await cell(0,1)).toMatchObject({value:{kind:"number",value:15}});
      expect(await cell(2,1)).toMatchObject({value:{kind:"number",value:18}});
      expect(await cell(1,6)).toMatchObject({value:{kind:"number",value:8}});
      expect(await cell(0,7)).toMatchObject({value:{kind:"number",value:4}});
      expect(await cell(1,7)).toMatchObject({value:{kind:"number",value:6}});
    };
    await view.press("s",{modifiers:["Meta","Shift"]});const native=await download("Untitled spreadsheet.msheet");
    const previous=await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
    await view.press("n",{modifiers:["Meta"]});
    await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId !== ${JSON.stringify(previous)}`);
    await open(native);expect((await ui.document()).sheets).toEqual(expected);
    await view.click('[aria-controls="app-menu-file"]');
    await ui.wait(`!!document.querySelector('[data-testid="app-menu-submenu-file-download"]')`);
    await view.click('[data-testid="app-menu-submenu-file-download"]');
    await ui.wait(`!!document.querySelector('[data-command-id="file-download-xlsx"]')`);
    await view.click('[data-command-id="file-download-xlsx"]');
    const xlsx=await download("Untitled spreadsheet.xlsx");
    const nativeId=await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
    await view.press("n",{modifiers:["Meta"]});
    await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId !== ${JSON.stringify(nativeId)}`);
    const emptyId=await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
    await ui.goTo("B1");await ui.value("");
    await open(xlsx);
    await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId !== ${JSON.stringify(emptyId)}`);
    await view.reload();await ui.goTo("B1");await ui.value("=LET(x,A1,x*3)");
    expect(await cell(0,3)).toMatchObject({value:{kind:"number",value:16}});
    await Bun.write(new URL("../../../../.tmp/let/browser-let.png",import.meta.url),await view.screenshot({format:"png"}));
  }finally{await rm(directory,{recursive:true,force:true});}
}
