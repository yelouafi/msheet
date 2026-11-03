import {expect,test} from "bun:test";
import {mkdir,readdir,rm} from "node:fs/promises";
import {resolve} from "node:path";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {nativeWorkbookBrowser} from "./native-browser";
import {waitForLazySurfaces} from "./workbook-test-controls";

// Imported fixture created by local Excel16.114 on2026-10-20, including a blank-cell note.
test("compiled notes: imported/plain text, keyboard CRUD/history, narrow layout, native/XLSX reopen",async()=>{
  const output=resolve(import.meta.dir,"../../../../.tmp/cell-note/browser"),downloads=resolve(output,"downloads");
  await mkdir(output,{recursive:true});await rm(downloads,{recursive:true,force:true});await mkdir(downloads);
  const server=await startCompiledWorkbookServer();
  await using view=new Bun.WebView({width:1100,height:800,dataStore:"ephemeral",backend:{type:"chrome",url:false}});
  try {
    const ui=await nativeWorkbookBrowser(view,server.origin);
    await view.cdp("Browser.setDownloadBehavior",{behavior:"allow",downloadPath:downloads});
    const all=async()=>{
      await view.cdp("Input.dispatchKeyEvent",{type:"keyDown",key:"a",code:"KeyA",modifiers:4,windowsVirtualKeyCode:65,commands:["SelectAll"]});
      await view.cdp("Input.dispatchKeyEvent",{type:"keyUp",key:"a",code:"KeyA",modifiers:4,windowsVirtualKeyCode:65});
    };
    const type=async(selector:string,text:string)=>{await view.click(selector);await all();if(text)await view.type(text);else await view.press("Backspace");};
    const open=async(path:string)=>{
      const before=await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
      const {root}=await view.cdp("DOM.getDocument"),{nodeId}=await view.cdp("DOM.querySelector",{nodeId:root.nodeId,selector:'[data-testid="workbook-open-file"]'});
      await view.cdp("DOM.setFileInputFiles",{nodeId,files:[path]});
      await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId !== ${JSON.stringify(before)}`);await ui.saved();
    };
    const button=async(text:string)=>{await waitForLazySurfaces(view);
      const point=await view.evaluate(`(()=>{const e=Array.from(document.querySelectorAll('[data-testid="note-dialog"] button')).find(e=>e.textContent.trim()===${JSON.stringify(text)});if(!e)throw Error('Missing '+${JSON.stringify(text)});const r=e.getBoundingClientRect();return{x:r.left+r.width/2,y:r.top+r.height/2}})()`) as {x:number;y:number};await view.click(point.x,point.y);
    };
    const finder=async(id:string,query:string,keyboard=false)=>{
      if(keyboard)await view.press("/",{modifiers:["Alt"]});else await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
      await ui.wait(`!!document.querySelector('[data-testid="command-finder-input"]')`);
      await ui.wait(`document.activeElement?.getAttribute('data-testid')`,"command-finder-input");await view.type(query);
      await ui.wait(`!!document.querySelector('[role="option"][data-command-id="${id}"]:not(:disabled)')`);
      if(keyboard){await view.press("Enter");}else{await view.evaluate(`document.querySelector('[role="option"][data-command-id="${id}"]').scrollIntoView({block:'nearest'})`);await view.click(`[role="option"][data-command-id="${id}"]`);}
    await waitForLazySurfaces(view);
    };
    const context=async(id:string,keyboard=false)=>{
      if(keyboard){
        await view.cdp("Input.dispatchKeyEvent",{type:"keyDown",key:"F10",code:"F10",modifiers:8,windowsVirtualKeyCode:121});
        await view.cdp("Input.dispatchKeyEvent",{type:"keyUp",key:"F10",code:"F10",modifiers:8,windowsVirtualKeyCode:121});
      }else{
        const {x,y}=await ui.cellPoint(0,0);await view.cdp("Input.dispatchMouseEvent",{type:"mousePressed",x,y,button:"right",buttons:2,clickCount:1});await view.cdp("Input.dispatchMouseEvent",{type:"mouseReleased",x,y,button:"right",buttons:0,clickCount:1});
      }
      await ui.wait(`!!document.querySelector('[data-testid="workbook-context-${id}"]')`);
      if(keyboard){
        for(let n=0;n<70;n++){
          if(await view.evaluate(`document.activeElement?.getAttribute('data-testid') === 'workbook-context-${id}'`))break;
          await view.press("ArrowDown");
        }
        await ui.wait(`document.activeElement?.getAttribute('data-testid')`,`workbook-context-${id}`);await view.press("Enter");
      }else{await view.evaluate(`document.querySelector('[data-testid="workbook-context-${id}"]').scrollIntoView({block:'nearest'})`);await view.click(`[data-testid="workbook-context-${id}"]`);}
      await ui.wait(`!!document.querySelector('[data-testid="note-dialog"]')`);
    };
    const closed=async()=>{await ui.wait(`!!document.querySelector('[data-testid="note-dialog"]')`,false);await ui.wait(`document.activeElement?.getAttribute('data-testid')`,"workbook-grid");await ui.saved();};
    const editCell=async(cell:string,text:string)=>{await ui.goTo(cell);await type(ui.formula,text);await view.press("Enter");await ui.saved();};
    const note=async(row:number,col:number)=>{const doc=await ui.document();return doc.sheets[doc.sheetOrder[0]].cells.find(c=>c.row===row&&c.col===col)?.data.note;};
    const saveNote=async(text:string)=>{await type('[data-testid="note-input"]',text);await button("Save note");await closed();};
    await open(process.env.MSHEET_NOTE_INPUT?resolve(process.env.MSHEET_NOTE_INPUT):resolve(import.meta.dir,"../fixtures/excel-notes.xlsx"));
    await ui.goTo("A1");await context("note.view");
    expect(await view.evaluate(`document.querySelector('[data-testid="note-text"]').textContent`)).toBe("First line\n<b>Plain text</b> https://example.com");
    expect(await view.evaluate(`document.querySelectorAll('[data-testid="note-dialog"] a,[data-testid="note-dialog"] b').length`)).toBe(0);
    const author=await view.evaluate(`document.querySelector('[data-testid="note-author"]').value`);
    await Bun.write(resolve(output,"imported-note.png"),await view.screenshot({format:"png"}));await view.press("Escape");await closed();
    await ui.goTo("C4");await context("note.view",true);expect(await view.evaluate(`document.querySelector('[data-testid="note-text"]').textContent`)).toBe("Note on an empty cell");await button("Close");await closed();
    await editCell("B2","=2+3");await ui.goTo("B2");await finder("note.add","add note",true);await saveNote("Formula note\nSecond line");
    expect(await note(1,1)).toEqual({author:"msheet",text:"Formula note\nSecond line"});await ui.value("=2+3");
    expect(await view.evaluate(`document.querySelector('[data-testid="workbook-grid"]').getAttribute('aria-description')`)).toContain("has a note");
    await ui.goTo("F6");await finder("note.add","add note");await saveNote("Blank cell note");expect(await note(5,5)).toEqual({author:"msheet",text:"Blank cell note"});
    await finder("note.edit","edit note");await type('[data-testid="note-input"]',"Cancelled draft");await view.press("Escape");await closed();expect((await note(5,5))?.text).toBe("Blank cell note");
    await finder("note.edit","edit note");await saveNote("Blank edited");
    await view.press("z",{modifiers:["Meta"]});await ui.saved();expect((await note(5,5))?.text).toBe("Blank cell note");
    await view.press("z",{modifiers:["Meta","Shift"]});await ui.saved();expect((await note(5,5))?.text).toBe("Blank edited");
    await finder("delete-note","delete note");await ui.saved();expect(await note(5,5)).toBeUndefined();
    await view.press("z",{modifiers:["Meta"]});await ui.saved();expect((await note(5,5))?.text).toBe("Blank edited");
    await view.press("z",{modifiers:["Meta","Shift"]});await ui.saved();expect(await note(5,5)).toBeUndefined();
    await view.press("z",{modifiers:["Meta"]});await ui.saved();
    await ui.goTo("G7");await finder("note.add","add note");await button("Save note");await closed();expect(await note(6,6)).toEqual({author:"msheet",text:""});
    await view.cdp("Emulation.setDeviceMetricsOverride",{width:700,height:650,deviceScaleFactor:1,mobile:false});
    await ui.goTo("A1");await context("note.view",true);await button("Edit note");await saveNote("First line\n<b>Plain text</b> https://example.com");expect((await note(0,0))?.author).toBe(author);
    await ui.goTo("B2");await finder("note.view","view note",true);
    expect(await view.evaluate(`document.querySelector('[data-testid="note-dialog"]').getBoundingClientRect().right <= innerWidth`)).toBe(true);
    await Bun.write(resolve(output,"narrow-note.png"),await view.screenshot({format:"png"}));await button("Close");await closed();
    for(const [extension,id,query]of[["msheet","file-save-copy","save copy"],["xlsx","file-download-xlsx","download xlsx"]]){
      await finder(id,query);const deadline=Date.now()+8000;
      while(!(await readdir(downloads)).some(f=>f.endsWith("."+extension))&&Date.now()<deadline)await Bun.sleep(50);
      expect((await readdir(downloads)).filter(f=>f.endsWith("."+extension))).toHaveLength(1);
    }
    for(const extension of["msheet","xlsx"]){
      const file=(await readdir(downloads)).find(f=>f.endsWith("."+extension))!;await open(resolve(downloads,file));
      expect(await note(1,1)).toEqual({author:"msheet",text:"Formula note\nSecond line"});expect((await note(5,5))?.text).toBe("Blank edited");expect(await note(6,6)).toEqual({author:"msheet",text:""});
      await ui.goTo("B2");await ui.value("=2+3");await finder("note.edit","edit note");await saveNote("Continued after "+extension);expect((await note(1,1))?.text).toBe("Continued after "+extension);await ui.value("=2+3");
    }
    await Bun.write(resolve(output,"continued.png"),await view.screenshot({format:"png"}));
    await finder("note.edit","edit note");await Bun.write(resolve(output,"edit-note.png"),await view.screenshot({format:"png"}));await button("Cancel");await closed();
    await ui.goTo("H8");await finder("note.add","add note");await type('[data-testid="note-author"]',"");
    expect(await view.evaluate(`document.querySelector('[data-testid="note-save"]').disabled`)).toBe(true);
    await Bun.write(resolve(output,"disabled-author.png"),await view.screenshot({format:"png"}));await button("Cancel");await closed();
    // Configure the browser's preferred language for the localized startup check.
    // Native select popups do not accept Bun/CDP keyboard selection on this host.
    await view.cdp("Emulation.setUserAgentOverride",{userAgent:await view.evaluate("navigator.userAgent"),acceptLanguage:"fr-FR,fr"});
    await view.navigate(server.origin);
    await ui.wait(`!!document.querySelector('[data-testid="workbook-grid"]')`);
    await ui.goTo("G7");await finder("note.view","afficher la note",true);
    expect(await view.evaluate(`document.querySelector('[data-testid="note-text"]').textContent`)).toBe("Cette note est vide.");
    await Bun.write(resolve(output,"french-empty.png"),await view.screenshot({format:"png"}));await button("Modifier la note");
    await Bun.write(resolve(output,"french-edit.png"),await view.screenshot({format:"png"}));await button("Annuler");await ui.wait(`!!document.querySelector('[data-testid="note-dialog"]')`,false);await ui.wait(`document.activeElement?.getAttribute('data-testid')`,"workbook-grid");

  }finally{server.server.stop(true);}
},90000);
