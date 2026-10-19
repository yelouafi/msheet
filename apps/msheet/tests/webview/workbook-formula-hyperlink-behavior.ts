import {expect} from "bun:test";
import {mkdtemp,rm} from "node:fs/promises";
import {tmpdir} from "node:os";
import {join} from "node:path";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {nativeWorkbookBrowser} from "./native-browser";

export async function exerciseFormulaHyperlinks(view:Bun.WebView,origin:string){
 const directory=await mkdtemp(join(tmpdir(),'msheet-hyperlink-')),visits:string[]=[];
 const destination=Bun.serve({hostname:'127.0.0.1',port:0,fetch(request){const path=new URL(request.url).pathname;if(path!=='/favicon.ico')visits.push(path);return new Response('Controlled formula hyperlink destination');}});
 try{
  const ui=await nativeWorkbookBrowser(view,origin),base=`http://127.0.0.1:${destination.port}`;
  await view.cdp('Browser.setDownloadBehavior',{behavior:'allow',downloadPath:directory});
  // Observe the real effect boundary while forwarding every legitimate open.
  await view.evaluate(`(()=>{window.__hyperlinkOpens=[];const open=window.open.bind(window);window.open=(...args)=>{window.__hyperlinkOpens.push(args[0]);return open(...args);};})()`);
  const edit=async(reference:string,input:string)=>{
   await ui.goTo(reference);await view.click(ui.formula);
   await view.cdp('Input.dispatchKeyEvent',{type:'keyDown',key:'a',code:'KeyA',modifiers:4,windowsVirtualKeyCode:65,commands:['SelectAll']});
   await view.cdp('Input.dispatchKeyEvent',{type:'keyUp',key:'a',code:'KeyA',modifiers:4,windowsVirtualKeyCode:65});
   await view.type(input);await view.press('Enter');await ui.goTo(reference);await ui.value(input);await ui.saved();
  };
  const cell=async(row:number,col:number)=>{
   const doc=await ui.document(),loaded=loadWorkbookRuntime(doc,{formulaFunctionPacks:FORMULA_FUNCTION_PACKS},error=>{throw error;});
   expect(loaded.status).toBe('loaded');if(loaded.status!=='loaded')throw Error(loaded.message);
   try{const cell=loaded.runtime.snapshot().cell(doc.sheetOrder[0]!,{row,col});return cell===undefined?undefined:JSON.parse(JSON.stringify(cell));}finally{loaded.runtime.dispose();}
  };
  const click=async(row:number,col:number)=>{
   const {x,y}=await ui.cellPoint(row,col);
   await view.cdp('Input.dispatchMouseEvent',{type:'mousePressed',x,y,button:'left',buttons:1,clickCount:1,modifiers:4});
   await view.cdp('Input.dispatchMouseEvent',{type:'mouseReleased',x,y,button:'left',buttons:0,clickCount:1,modifiers:4});
  };
  const visited=async(expected:string[])=>{
   const deadline=Date.now()+5000;while(visits.length<expected.length&&Date.now()<deadline)await Bun.sleep(50);
   expect(visits).toEqual(expected);
   const {targetInfos}=await view.cdp('Target.getTargets');
   for(const target of targetInfos)if(target.url.startsWith(base+'/'))await view.cdp('Target.closeTarget',{targetId:target.targetId});
   await view.cdp('Page.bringToFront');
  };
  const formula='=IF(C1,LET(x,HYPERLINK(A1,"Same"),x),"Same")';
  await edit('A1',`${base}/one`);await edit('A2',`${base}/two`);await edit('A3',`${base}/three`);
  await edit('C1','TRUE');await edit('C2','TRUE');await edit('C3','TRUE');await edit('B1',formula);await edit('D1','=LEN(B1)');
  expect(await cell(0,1)).toMatchObject({value:'Same',formulaHyperlinkTarget:`${base}/one`});
  expect(await cell(0,3)).toMatchObject({value:{kind:'number',value:4}});expect(visits).toEqual([]);expect(await view.evaluate('window.__hyperlinkOpens')).toEqual([]);
  await click(0,1);await visited(['/one']);
  await edit('A1',`${base}/two`);expect(await cell(0,1)).toMatchObject({value:'Same',formulaHyperlinkTarget:`${base}/two`});await click(0,1);await visited(['/one','/two']);
  await ui.goTo('B1');await view.press('z',{modifiers:['Meta']});await ui.saved();await click(0,1);await visited(['/one','/two','/one']);
  await view.press('z',{modifiers:['Meta','Shift']});await ui.saved();await click(0,1);await visited(['/one','/two','/one','/two']);
  await edit('C1','FALSE');expect((await cell(0,1)).formulaHyperlinkTarget).toBeUndefined();await click(0,1);await Bun.sleep(100);expect(visits).toHaveLength(4);
  await edit('C1','TRUE');await edit('B1','Same');await click(0,1);await Bun.sleep(100);expect(visits).toHaveLength(4);
  await view.press('z',{modifiers:['Meta']});await ui.saved();expect((await cell(0,1)).formulaHyperlinkTarget).toBe(`${base}/two`);
  await edit('B1','');expect((await cell(0,1))?.formulaHyperlinkTarget).toBeUndefined();
  await view.press('z',{modifiers:['Meta']});await ui.saved();await ui.goTo('B1');await ui.value(formula);
  await ui.goTo('B1:B2');await view.press('d',{modifiers:['Control']});await ui.saved();
  expect(await cell(1,1)).toMatchObject({input:'=IF(C2,LET(x,HYPERLINK(A2,"Same"),x),"Same")',formulaHyperlinkTarget:`${base}/two`});
  const clipboard=async(key:string,command:string)=>{
   await view.cdp('Input.dispatchKeyEvent',{type:'keyDown',key,code:`Key${key.toUpperCase()}`,modifiers:4,windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0),commands:[command]});
   await view.cdp('Input.dispatchKeyEvent',{type:'keyUp',key,code:`Key${key.toUpperCase()}`,modifiers:4,windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0)});
  };
  await ui.goTo('B1');await clipboard('c','Copy');await ui.goTo('B3');await clipboard('v','Paste');await ui.saved();
  expect(await cell(2,1)).toMatchObject({input:'=IF(C3,LET(x,HYPERLINK(A3,"Same"),x),"Same")',formulaHyperlinkTarget:`${base}/three`});
  await view.press('Escape');await edit('F1','=HYPERLINK("#H6","Jump")');await click(0,5);await ui.wait(`document.querySelector('[data-testid="active-cell-label"]').value`,'H6');
  await edit('F2','=HYPERLINK("javascript:window.__hyperlinkExecuted=1","Unsafe")');
  const beforeUnsafeOpens=await view.evaluate('window.__hyperlinkOpens'),beforeUnsafeTargets=(await view.cdp('Target.getTargets')).targetInfos.map((target:{targetId:string})=>target.targetId).sort();
  await click(1,5);
  expect(await view.evaluate('window.__hyperlinkOpens')).toEqual(beforeUnsafeOpens);
  expect((await view.cdp('Target.getTargets')).targetInfos.map((target:{targetId:string})=>target.targetId).sort()).toEqual(beforeUnsafeTargets);
  expect(await view.evaluate('window.__hyperlinkExecuted')).toBeUndefined();
  const download=async(name:string)=>{const path=join(directory,name),deadline=Date.now()+8000;do{if(await Bun.file(path).exists())return path;await Bun.sleep(50);}while(Date.now()<deadline);throw Error('Missing '+name);};
  const blank=async()=>{const previous=await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);await view.press('n',{modifiers:['Meta']});await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId!==${JSON.stringify(previous)}`);await ui.goTo('B1');await ui.value('');};
  const open=async(path:string)=>{
   const previous=await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`),{root}=await view.cdp('DOM.getDocument');
   const {nodeId}=await view.cdp('DOM.querySelector',{nodeId:root.nodeId,selector:'[data-testid="workbook-open-file"]'});await view.cdp('DOM.setFileInputFiles',{nodeId,files:[path]});
   await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId!==${JSON.stringify(previous)} && !!document.querySelector('[data-testid="workbook-grid"]')`);
   await ui.goTo('B1');await ui.value(formula);await ui.saved();expect((await cell(0,1)).formulaHyperlinkTarget).toBe(`${base}/two`);expect((await cell(2,1)).formulaHyperlinkTarget).toBe(`${base}/three`);
  };
  await view.press('s',{modifiers:['Meta','Shift']});const native=await download('Untitled spreadsheet.msheet');await blank();await open(native);await click(2,1);await visited(['/one','/two','/one','/two','/three']);
  await view.click('[aria-controls="app-menu-file"]');await ui.wait(`!!document.querySelector('[data-testid="app-menu-submenu-file-download"]')`);await view.click('[data-testid="app-menu-submenu-file-download"]');await ui.wait(`!!document.querySelector('[data-command-id="file-download-xlsx"]')`);await view.click('[data-command-id="file-download-xlsx"]');
  const xlsx=await download('Untitled spreadsheet.xlsx');await blank();await open(xlsx);await click(0,1);await visited(['/one','/two','/one','/two','/three','/two']);
  await view.reload();await ui.goTo('B1');await ui.value(formula);await click(2,1);await visited(['/one','/two','/one','/two','/three','/two','/three']);
  await edit('C1','FALSE');await click(0,1);await Bun.sleep(100);expect(visits).toHaveLength(7);expect((await cell(0,1)).hyperlink).toBeUndefined();
  await edit('B1','Same');expect((await cell(0,1)).formulaHyperlinkTarget).toBeUndefined();
  const width=await view.evaluate('innerWidth');
  const capture=async(state:string)=>Bun.write(new URL(`../../../../.tmp/hyperlink/browser-${width}-${state}.png`,import.meta.url),await view.screenshot({format:'png'}));
  await capture('plain');
  const menu=async(row:number,col:number)=>{
   const {x,y}=await ui.cellPoint(row,col);
   await view.cdp('Input.dispatchMouseEvent',{type:'mousePressed',x,y,button:'right',buttons:2,clickCount:1});
   await view.cdp('Input.dispatchMouseEvent',{type:'mouseReleased',x,y,button:'right',buttons:0,clickCount:1});
   await ui.wait(`!!document.querySelector('[data-testid="workbook-context-menu"]')`);
   const rect=await view.evaluate(`(()=>{const r=document.querySelector('[data-testid="workbook-context-menu"]').getBoundingClientRect();return{x:r.left+30,y:r.top+80};})()`);
   await view.cdp('Input.dispatchMouseEvent',{type:'mouseWheel',...rect,deltaX:0,deltaY:10000});
   await ui.wait(`(()=>{const r=document.querySelector('[data-testid="workbook-context-hyperlink.open"]').getBoundingClientRect();return r.top>0&&r.bottom<innerHeight;})()`);
  };
  await menu(1,5);expect(await view.evaluate(`document.querySelector('[data-testid="workbook-context-hyperlink.open"]')?.disabled`)).toBe(true);await capture('unsafe-menu');await view.press('Escape');
  await menu(1,1);expect(await view.evaluate(`document.querySelector('[data-testid="workbook-context-hyperlink.open"]')?.disabled`)).toBe(false);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-context-hyperlink.edit"]')?.disabled`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-context-hyperlink.remove"]')?.disabled`)).toBe(true);
  await capture('linked-menu');await view.click('[data-testid="workbook-context-hyperlink.open"]');await visited(['/one','/two','/one','/two','/three','/two','/three','/two']);
 }finally{destination.stop(true);await rm(directory,{recursive:true,force:true});}
}
