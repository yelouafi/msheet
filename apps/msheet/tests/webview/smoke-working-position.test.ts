import {expect,test} from "bun:test";
import {mkdir} from "node:fs/promises";
import {resolve} from "node:path";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {nativeWorkbookBrowser} from "./native-browser";
import {readActiveLibraryRecord} from "./workbook-library-storage";

test("compiled working position: independent workbooks, sheets, reload, dimensions and narrow layout", async () => {
  const output = resolve(import.meta.dir,"../../../../.tmp/working-position/browser"); await mkdir(output,{recursive:true});
  const server = await startCompiledWorkbookServer();
  await using view = new Bun.WebView({width:1100,height:800,dataStore:"ephemeral",backend:{type:"chrome",url:false}});
  try {
    const ui = await nativeWorkbookBrowser(view,server.origin);
    const id = () => view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`) as Promise<string>;
    const selectedSheet = () => view.evaluate(`document.querySelector('[role="tab"][aria-selected="true"]').dataset.sheetId`) as Promise<string>;
    const textButton = async (selector:string,text:string) => {
      const point = await view.evaluate(`(() => {const element=Array.from(document.querySelectorAll(${JSON.stringify(selector)})).find(e=>e.textContent.trim()===${JSON.stringify(text)});if(!element)throw Error('Missing button '+${JSON.stringify(text)});const r=element.getBoundingClientRect();return{x:r.left+r.width/2,y:r.top+r.height/2};})()`) as {x:number;y:number};
      await view.click(point.x,point.y);
    };
    const all = async () => {
      await view.cdp("Input.dispatchKeyEvent",{type:"keyDown",key:"a",code:"KeyA",modifiers:4,windowsVirtualKeyCode:65,commands:["SelectAll"]});
      await view.cdp("Input.dispatchKeyEvent",{type:"keyUp",key:"a",code:"KeyA",modifiers:4,windowsVirtualKeyCode:65});
    };
    const edit = async (reference:string,input:string) => {await ui.goTo(reference);await view.click(ui.formula);await all();await view.type(input);await view.press("Enter");await ui.saved();};
    const library = async () => {
      await view.click('[data-testid="app-menu-bar"] button[aria-controls="app-menu-file"]');await view.click('[data-command-id="file-workbooks"]');
      await ui.wait(`!!document.querySelector('[data-testid="workbook-library"] [data-testid="library-entry"]')`);
    };
    const open = async (target:string) => {
      await library();await textButton(`[data-testid="library-entry"][data-workbook-id="${target}"] button`,"Open");
      await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`,target);await ui.saved();
    };
    const sheet = async (target:string) => {await view.click(`[role="tab"][data-sheet-id="${target}"]`);await ui.wait(`document.querySelector('[role="tab"][aria-selected="true"]').dataset.sheetId`,target);};
    const position = (target:string) => view.evaluate(`JSON.parse(localStorage.getItem('msheet-working-position:'+${JSON.stringify(target)})??'null')`) as Promise<any>;
    const stored = () => view.evaluate(`(${readActiveLibraryRecord}).then(r=>({entry:r.entry,bytes:Array.from(r.document)}))`);
    const reload = async () => {
      const previous = await view.evaluate("performance.timeOrigin");
      try {await view.cdp("Page.reload",{ignoreCache:true});}
      catch (error) {if (!String(error).includes("Inspected target navigated or closed")) throw error;}
      const deadline = Date.now()+8000;
      while (true) {
        try {if (await view.evaluate(`performance.timeOrigin !== ${previous} && document.readyState === 'complete'`)) break;}
        catch (error) {if (!String(error).includes("Inspected target navigated or closed")) throw error;}
        if (Date.now()>deadline) throw Error("Reload did not complete");
        await Bun.sleep(50);
      }
      await ui.wait(`!!document.querySelector('[data-testid="workbook-grid"]')`);await ui.saved();
    };
    const command = async (commandId:string,query:string) => {
      await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
      await view.click('[data-testid="command-finder-input"]');await view.type(query);
      await ui.wait(`!!document.querySelector('[role="option"][data-command-id="${commandId}"]:not(:disabled)')`);
      await view.evaluate(`document.querySelector('[role="option"][data-command-id="${commandId}"]').scrollIntoView({block:'nearest'})`);
      await view.click(`[role="option"][data-command-id="${commandId}"]`);await ui.saved();
    };
    const first = await id();
    await edit("B3","First sheet");await ui.goTo("B3");
    await view.click('button[aria-label="Add sheet"]');await ui.saved();expect(await selectedSheet()).toBe("sheet-2");
    await edit("M80","Return here");const before = await stored();await ui.goTo("M80:N81");
    await ui.wait(`JSON.parse(localStorage.getItem('msheet-working-position:'+${JSON.stringify(first)})??'null')?.navigation.selections['sheet-2']?.ranges?.[0]?.end.row`,80);
    const saved = await position(first);expect(saved.navigation.activeSheetId).toBe("sheet-2");
    expect(saved.navigation.selections['sheet-2'].ranges).toEqual([{start:{row:79,col:12},end:{row:80,col:13}}]);
    expect(saved.positions['sheet-2'].scrollTop).toBeGreaterThan(1000);expect(saved.positions['sheet-2'].scrollLeft).toBeGreaterThan(0);
    expect(await stored()).toEqual(before);
    await Bun.write(resolve(output,"sheet2-m80.png"),await view.screenshot({format:"png"}));
    await library();await textButton('[data-testid="workbook-library"] button',"New workbook");
    await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId !== ${JSON.stringify(first)}`);
    const second = await id();await edit("D12","Second workbook");await ui.goTo("D12");
    await open(first);expect(await selectedSheet()).toBe("sheet-2");await ui.value("Return here");
    await ui.wait(`document.querySelector('[data-testid="active-cell-label"]').value`,"M80:N81");
    await Bun.sleep(650);expect((await position(first)).positions).toEqual(saved.positions);expect(await stored()).toEqual(before);
    await sheet("sheet-1");await ui.value("First sheet");await sheet("sheet-2");await ui.value("Return here");
    await reload();expect(await id()).toBe(first);expect(await selectedSheet()).toBe("sheet-2");
    await ui.wait(`document.querySelector('[data-testid="active-cell-label"]').value`,"M80:N81");await ui.value("Return here");
    await Bun.sleep(650);expect((await position(first)).positions).toEqual(saved.positions);expect(await stored()).toEqual(before);
    await Bun.write(resolve(output,"reloaded.png"),await view.screenshot({format:"png"}));
    // Rename retains stable sheet identity and place.
    await view.click('[role="tab"][aria-selected="true"]',{clickCount:2});await view.click('input[aria-label="Rename sheet"]');await all();await view.type("Working report");await view.press("Enter");await ui.saved();
    await open(second);await ui.value("Second workbook");await open(first);await ui.value("Return here");
    expect(await selectedSheet()).toBe("sheet-2");
    await view.cdp("Emulation.setDeviceMetricsOverride",{width:700,height:650,deviceScaleFactor:1,mobile:false});await reload();
    expect(await selectedSheet()).toBe("sheet-2");await ui.value("Return here");
    await Bun.sleep(650);expect((await position(first)).positions['sheet-2']).toEqual(saved.positions['sheet-2']);
    // Editing reveals the restored selection in the narrower viewport.
    await view.click(ui.formula);await all();await view.type("unfinished draft");await reload();await ui.value("Return here");
    expect(JSON.stringify(await position(first))).not.toContain("unfinished draft");
    expect(await view.evaluate(`!!document.querySelector('[role="dialog"]')`)).toBe(false);
    await edit("M80","Continued editing");await ui.goTo("M80");
    await Bun.write(resolve(output,"narrow-continued.png"),await view.screenshot({format:"png"}));
    // Structural deletion rebases navigation within the existing fixed-size grid.
    await ui.goTo("A50:Z100");await command("delete-rows","delete rows");
    await ui.goTo("A1");
    const point = await view.evaluate(`(() => {const r=document.querySelector('[data-testid="grid-viewport-canvas"]').getBoundingClientRect();return{x:r.left+150,y:r.top+12};})()`) as {x:number;y:number};
    await view.cdp("Input.dispatchMouseEvent",{type:"mousePressed",...point,button:"left",buttons:1,clickCount:1});
    await view.cdp("Input.dispatchMouseEvent",{type:"mouseMoved",x:point.x+40,y:point.y,button:"left",buttons:1});
    await view.cdp("Input.dispatchMouseEvent",{type:"mouseReleased",x:point.x+40,y:point.y,button:"left",buttons:0,clickCount:1});
    await ui.saved();expect((await ui.document()).sheets['sheet-2'].columnWidths[0]).toBe(140);
    await ui.goTo("M80");await open(second);await open(first);await reload();
    await ui.value("");expect((await ui.document()).sheets['sheet-2'].columnWidths[0]).toBe(140);
    expect((await position(first)).navigation.selections['sheet-2'].activeCell).toEqual({row:79,col:12});
    await view.click('[data-testid="workbook-sheet-actions"]');await textButton('[role="menu"] button',"Hide sheet");await ui.saved();
    expect(await selectedSheet()).toBe("sheet-1");await reload();expect(await selectedSheet()).toBe("sheet-1");
    // A newly deleted sheet's record must not displace the surviving tab.
    await view.click('button[aria-label="Add sheet"]');await ui.saved();
    const removed = await selectedSheet();await ui.goTo("F20");
    await view.click('[data-testid="workbook-sheet-actions"]');await textButton('[role="menu"] button',"Delete sheet");
    await textButton('[role="dialog"] button',"Delete sheet");await ui.saved();await reload();
    expect(await selectedSheet()).toBe("sheet-1");await Bun.sleep(650);
    expect((await position(first)).navigation.selections[removed]).toBeUndefined();
    await edit("B3","Still editable");await ui.goTo("B3");await ui.value("Still editable");
  } finally {server.server.stop(true);}
},90000);
