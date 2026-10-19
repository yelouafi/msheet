import {test, expect, beforeAll, afterAll} from 'bun:test';
import {resolve} from 'node:path';
import {mkdir,rm} from 'node:fs/promises';
import {nativeWorkbookBrowser} from './native-browser';
import {startCompiledWorkbookServer} from './compiled-workbook-server';
import {clickWorkbookButton} from './workbook-test-controls';

// Opt-in assessment, not a capacity or release gate. Only normal production assets.
const root = resolve(import.meta.dir, '../../../..');
const inputs = resolve(root, 'docs/fixtures/practical-workflows');
const output = resolve(root, '.tmp/practical-workflows');
const selected = process.env.MSHEET_ASSESSMENT_FAMILY;
type UI = Awaited<ReturnType<typeof nativeWorkbookBrowser>>;
const runs: unknown[] = [];
let pasteboardSaved=false;
beforeAll(async()=>{
  await mkdir(output,{recursive:true});
  const compile=Bun.spawn(['swiftc',resolve(import.meta.dir,'fixtures/system-clipboard.swift'),'-o',resolve(output,'clipboard-helper')],{stdout:'ignore',stderr:'pipe'});
  expect(await compile.exited).toBe(0);
  const save=Bun.spawn([resolve(output,'clipboard-helper'),'save',resolve(output,'original-pasteboard.plist'),'assessment'],{stdout:'ignore',stderr:'pipe'});
  expect(await save.exited).toBe(0);pasteboardSaved=true;
},30000);
afterAll(async()=>{if(pasteboardSaved){const restore=Bun.spawn([resolve(output,'clipboard-helper'),'restore',resolve(output,'original-pasteboard.plist'),'assessment'],{stdout:'ignore',stderr:'pipe'});expect(await restore.exited).toBe(0);await rm(resolve(output,'original-pasteboard.plist'));}});

function scenario(name: string, file: string, sheetName: string, exercise: (ctx: any) => Promise<void>, width=1440) {
  if (selected && !selected.split(',').some(part=>name.includes(part))) return;
  test(name, async () => {
    await mkdir(output,{recursive:true});
    const downloadDir=resolve(output,name+'-downloads');await rm(downloadDir,{recursive:true,force:true});await mkdir(downloadDir,{recursive:true});
    const server=await startCompiledWorkbookServer();
    await using view=new Bun.WebView({width,height:900,backend:{type:'chrome',url:false},dataStore:'ephemeral'});
    const actions: string[]=[]; const checks: unknown[]=[]; const findings: unknown[]=[];
    let ui: UI;
    const act=async(label:string,fn:()=>Promise<unknown>)=>{await fn();actions.push(label);console.log(`${name}: ${actions.length}. ${label}`);};
    try {
      ui=await nativeWorkbookBrowser(view,server.origin);
      await Bun.write(resolve(output,'browser-configuration.json'),JSON.stringify({bun:Bun.version,baselineRevision:'e8279768924e085d1a85e5e83f290d2f6c328460',browser:await view.cdp('Browser.getVersion'),viewport:{width,height:900}},null,2));
      await view.cdp('Browser.setDownloadBehavior',{behavior:'allow',downloadPath:downloadDir});
      const fileInput=async(path:string,id='workbook-open-file')=>{
        const previous=await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId`);
        const {root}=await view.cdp('DOM.getDocument');const {nodeId}=await view.cdp('DOM.querySelector',{nodeId:root.nodeId,selector:`[data-testid="${id}"]`});
        await view.cdp('DOM.setFileInputFiles',{nodeId,files:[resolve(inputs,path)]});
        if(id==='workbook-open-file')await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId!==${JSON.stringify(previous)}&&!!document.querySelector('[data-testid="workbook-grid"]')`);
      };
      const document=async()=>JSON.parse(JSON.stringify(await ui.document()));
      const sheet=async(name:string)=>{
        await ui.wait(`Array.from(document.querySelectorAll('[role="tab"]')).some(n=>n.textContent.trim()===${JSON.stringify(name)})`);
        const id=await view.evaluate(`Array.from(document.querySelectorAll('[role="tab"]')).find(n=>n.textContent.trim()===${JSON.stringify(name)})?.getAttribute('data-sheet-id')`);
        if(!id)throw Error('Missing sheet '+name);
        await view.click(`[role="tab"][data-sheet-id="${id}"]`);await ui.saved();
      };
      const input=async(selector:string,text:string)=>{
        await view.click(selector);
        await view.cdp('Input.dispatchKeyEvent',{type:'keyDown',key:'a',code:'KeyA',modifiers:4,commands:['SelectAll']});
        await view.cdp('Input.dispatchKeyEvent',{type:'keyUp',key:'a',code:'KeyA',modifiers:4});
        await view.type(text);
      };
      const edit=async(ref:string,text:string)=>{
        await ui.goTo(ref);await input(ui.formula,text);await view.press('Enter');await ui.saved();
      };
      const paste=async(ref:string,text:string)=>{
        await ui.goTo(ref);
        // Browser UI clipboard event, not a runtime/session mutation.
        await view.evaluate(`(()=>{const d=new DataTransfer();d.setData('text/plain',${JSON.stringify(text)});document.querySelector('[data-testid="workbook-grid"]').dispatchEvent(new ClipboardEvent('paste',{clipboardData:d,bubbles:true,cancelable:true}));})()`);
        await ui.saved();
      };
      const copy=async(from:string,to:string,cut=false)=>{
        const chord=async(key:string,command:string)=>{await view.cdp('Input.dispatchKeyEvent',{type:'keyDown',key,code:'Key'+key.toUpperCase(),modifiers:4,windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0),commands:[command]});await view.cdp('Input.dispatchKeyEvent',{type:'keyUp',key,code:'Key'+key.toUpperCase(),modifiers:4,windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0)});};
        await ui.goTo(from);
        await chord(cut?'x':'c',cut?'Cut':'Copy');
        await ui.goTo(to);
        const previous=await view.evaluate(`document.querySelector('${ui.formula}').value`);
        await chord('v','Paste');
        await ui.wait(`document.querySelector('${ui.formula}').value!==${JSON.stringify(previous)}`);await ui.saved();await view.press('Escape');
      };
      const select=async(selector:string,value:string)=>{
        // A native HTML control's change event; no app-internal API.
        await view.evaluate(`(()=>{const n=document.querySelector(${JSON.stringify(selector)});if(!n||![...n.options].some(o=>o.value===${JSON.stringify(value)}))throw Error('Missing option '+${JSON.stringify(value)});n.value=${JSON.stringify(value)};n.dispatchEvent(new Event('change',{bubbles:true}));})()`);
        await view.evaluate(`new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))`);
      };
      const button=async(label:string)=>{
        const point=await view.evaluate(`(()=>{const root=document.querySelector('[aria-modal="true"]')??document;const nodes=[...root.querySelectorAll('button,[role="button"]')].filter(n=>(n.getAttribute('aria-label')===${JSON.stringify(label)}||n.textContent.trim()===${JSON.stringify(label)})&&!n.disabled);for(const n of nodes){let r=n.getBoundingClientRect();if(!r.width||!r.height)continue;n.scrollIntoView({block:'nearest'});r=n.getBoundingClientRect();const x=r.left+r.width/2,y=r.top+r.height/2;if(n.contains(document.elementFromPoint(x,y)))return{x,y};}return null;})()`) as any;
        if(point)await view.click(point.x,point.y);else await clickWorkbookButton(view,label);
      };
      const command=async(id:string,query:string)=>{
        await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
        await input('[data-testid="command-finder-input"]',query);
        await ui.wait(`document.querySelector('[data-testid="command-finder-input"]').value`,query);
        await view.evaluate(`new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))`);
        await ui.wait(`!!document.querySelector('[role="option"][data-command-id="${id}"]:not(:disabled)')`);
        await view.click(`[role="option"][data-command-id="${id}"]`);
        await ui.wait(`!document.querySelector('[data-testid="command-finder-layer"]')`);
        await view.evaluate(`new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))`);await ui.saved();
      };
      const cell=async(name:string,ref:string)=>{
        const d=await document(),id=d.sheetOrder.find((id:string)=>d.sheets[id].name===name);
        const [,letters,rs]=/^([A-Z]+)(\d+)$/.exec(ref)!;const row=Number(rs)-1,col=[...letters].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0)-1;
        const authored=d.sheets[id].cells.find((c:any)=>c.row===row&&c.col===col)?.data;
        const calculated=d.results.cells[id]?.find((c:any)=>c.row===row&&c.col===col)?.data;
        return {authored,calculated,value:calculated?.value??authored?.content?.value};
      };
      const plain=(value:any)=>value?.kind==='error'?value.type:value&&typeof value==='object'&&'value'in value?value.value:value;
      const check=async(name:string,ref:string,expected:any)=>{
        const result=await cell(name,ref), actual=plain(result.value);checks.push({name,ref,expected,actual});
        if(typeof expected==='number')expect(actual).toBeCloseTo(expected,7);else expect(actual).toEqual(expected);
      };
      const history=async(redo=false)=>{await button(redo?'Redo':'Undo');await ui.saved();};
      const reload=async(name:string)=>{const before=await document();await view.reload();await ui.saved();expect(await document()).toEqual(before);await sheet(name);};
      const filter=async(col:number,keep:string[])=>{
        await view.click(`[data-testid="workbook-table-filter-${col}"]`);
        await view.click('[data-testid="workbook-table-filter-auto-apply"]');
        const choices=await view.evaluate(`Array.from(document.querySelectorAll('[data-testid^="workbook-table-filter-value-"]')).map(n=>({id:n.getAttribute('data-testid'),label:n.querySelector('label')?.textContent.trim(),checked:n.querySelector('input')?.checked}))`) as any[];
        for(const choice of choices)if(choice.checked!==keep.includes(choice.label))await view.click(`[data-testid="${choice.id}"] input`);
        await view.click('[data-testid="workbook-table-filter-apply"]');await ui.saved();
      };
      if(file)await act('Open independent '+file,async()=>{await fileInput(file);await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`,file.replace('.xlsx',''));await ui.saved();});
      if(sheetName)await sheet(sheetName);
      await exercise({view,ui,act,document,sheet,input,edit,paste,copy,select,button,command,cell,plain,check,history,reload,filter,fileInput,findings,downloadDir});
      await Bun.write(resolve(output,name+'.png'),await view.screenshot({format:'png'}));
      const d=await document();await Bun.write(resolve(output,name+'.document.json'),JSON.stringify(d));
      runs.push({name,width,actions,checks,findings,outcome:'completed'});
    } catch(error) {
      console.error(name,error);
      await Bun.write(resolve(output,name+'-failure.png'),await view.screenshot({format:'png'}));
      await Bun.write(resolve(output,name+'-failure.html'),String(await view.evaluate('document.body.outerHTML')));
      if(ui!)await Bun.write(resolve(output,name+'-failure.document.json'),JSON.stringify(await ui.document()));
      runs.push({name,width,actions,checks,findings,outcome:'incomplete',error:String(error)});
      throw error;
    } finally {
      await Bun.write(resolve(output,name+'.evidence.json'),JSON.stringify(runs.at(-1),null,2));
      server.server.stop(true);
    }
  },180000);
}

scenario('01-budget','operations.xlsx','Budget',async({act,edit,paste,ui,view,check,history,reload,cell,command}:any)=>{
  await check('Budget','J8',1922.02);await check('Budget','J2',150.1);
  await check('Budget','N2',205.9);await check('Budget','O2',0.2570732874787984);
  await act('Change January Food transaction',()=>edit('E2','32.75'));await check('Budget','J8',1942.27);await check('Budget','J2',170.35);
  await act('Append March Office transaction',()=>paste('A62','TX0061\tMar\tOffice\tNew supplier\t48.6\tBank\tPurchase'));
  await check('Budget','J8',1990.87);
  await act('Change appended category',()=>edit('C62','Food'));
  await act('Clear summary rows before filling',async()=>{await ui.goTo('J3:L5');await command('clear-content','Clear content');});
  await act('Fill monthly summary formulas',async()=>{await ui.goTo('J2:L5');await view.press('d',{modifiers:['Control']});await ui.saved();});
  expect((await cell('Budget','J5')).authored.content.formula).toBe('=SUMIFS($E$2:$E$62,$C$2:$C$62,$I5,$B$2:$B$62,J$1)');
  await act('Undo formula fill',()=>history());await act('Redo formula fill',()=>history(true));
  await act('Reload saved budget and continue',()=>reload('Budget'));
  await act('Correct refund amount after reopen',()=>edit('E13','-15.25'));await check('Budget','J8',1996.15);
});

scenario('02-reconciliation','people.xlsx','Ledger',async({act,check,edit,filter,history,reload,document}:any)=>{
  await check('Ledger','J2',1783.3);await check('Ledger','K2',1780.8);await check('Ledger','L2',2.5);await check('Ledger','M2',2);
  await check('Ledger','H60',73.26);
  await act('Filter nonzero reconciliation differences',()=>filter(7,['2.5','73.26']));
  const d=await document(),id=d.sheetOrder.find((id:string)=>d.sheets[id].name==='Ledger');expect(Object.keys(d.results.filteredRows[id])).toHaveLength(58);
  await act('Undo discrepancy filter',()=>history());
  await act('Correct wrong charge',()=>edit('D6','24.88'));await check('Ledger','L2',0);
  await act('Repair duplicated identifier to missing bank ID',()=>edit('A60','R0059'));await check('Ledger','M2',1);await check('Ledger','H60',0);
  await act('Record corrected refund',()=>edit('D2','-25'));await check('Ledger','H2',-2);
  await act('Undo refund change',()=>history());await act('Redo refund change',()=>history(true));
  await act('Reload reconciled ledger',()=>reload('Ledger'));await check('Ledger','L2',-2);
});

scenario('03-orders','operations.xlsx','Orders',async({act,check,edit,sheet,copy,cell,history,reload,command,ui,view,filter,document}:any)=>{
  await check('Orders','L2',3850.53);await check('Orders','H2',10.2);
  await act('Increase invoice quantity',()=>edit('C2','4'));await check('Orders','H2',40.8);
  await act('Apply invoice discount',()=>edit('E2','0.15'));await check('Orders','H2',34.68);
  await sheet('Rates');await act('Change cross-sheet tax rate',()=>edit('B2','0.18'));await sheet('Orders');await check('Orders','H2',34.102);
  await act('Change hyperlink destination with same Invoice label',()=>edit('I2','http://127.0.0.1:9/updated'));await check('Orders','J2','Invoice');
  expect((await cell('Orders','J2')).calculated.hyperlinkTarget).toBe('http://127.0.0.1:9/updated');
  await act('Clear second invoice link before copying',()=>edit('J3',''));
  await act('Copy LET-bound link to next invoice',()=>copy('J2','J3'));
  expect((await cell('Orders','J3')).calculated.hyperlinkTarget).toBe('http://127.0.0.1:9/invoice/2');
  await act('Undo copied link',()=>history());await act('Redo copied link',()=>history(true));
  await act('Reload invoices and link metadata',()=>reload('Orders'));
  await act('Edit quantity after reopen',()=>edit('C2','5'));await check('Orders','H2',42.6275);
  await act('Mark revised invoice with bold formatting',async()=>{await ui.goTo('A2:J2');await command('format-bold','Bold');});
  await act('Sort linked invoice records by descending quantity',async()=>{await view.click('[data-testid="workbook-table-filter-2"]');await view.click('[data-testid="workbook-table-sort-desc"]');await ui.saved();});
  await check('Orders','A2','INV0007');await check('Orders','H2',132.16);await check('Orders','L2',3818.952);
  expect((await cell('Orders','J2')).calculated.hyperlinkTarget).toBe('http://127.0.0.1:9/invoice/7');
  const sorted=await document(),id=sorted.sheetOrder.find((id:string)=>sorted.sheets[id].name==='Orders'),revised=sorted.sheets[id].cells.find((c:any)=>c.col===0&&c.data.content.value==='INV0001');
  expect(revised.data.format.bold).toBe(true);
  expect(sorted.results.cells[id].find((c:any)=>c.row===revised.row&&c.col===9).data.hyperlinkTarget).toBe('http://127.0.0.1:9/updated');
  await act('Filter high-quantity linked invoices',()=>filter(2,['7']));
  const filtered=await document();expect(Object.keys(filtered.results.filteredRows[id])).toHaveLength(52);
  await act('Undo invoice filter with full metadata restoration',()=>history());expect(await document()).toEqual(sorted);
  await act('Redo invoice filter with full metadata restoration',()=>history(true));expect(await document()).toEqual(filtered);
  await act('Reload filtered linked invoices',()=>reload('Orders'));await check('Orders','H2',132.16);
});

scenario('04-inventory','operations.xlsx','Movements',async({act,check,sheet,ui,edit,paste,command,history,reload}:any)=>{
  await check('Movements','D2','Product 1');await check('Movements','F2',4.25);await check('Movements','G2',98);await check('Movements','D81','Missing');
  await act('Change order quantity',()=>edit('C2','4'));await check('Movements','F2',17);await check('Movements','G2',95);
  await sheet('Catalogue');await act('Change catalogue price',()=>edit('C2','5.75'));await sheet('Movements');await check('Movements','F2',23);
  await sheet('Catalogue');await act('Add missing catalogue product',()=>paste('A62','MISSING\tSpecial part\t11.5\t35\tSupplier 8'));await sheet('Movements');await check('Movements','D81','Special part');await check('Movements','F81',57.5);
  await sheet('Catalogue');
  await act('Insert catalogue row above first product',async()=>{await ui.goTo('A2');await command('insert-rows-above','Insert row');await ui.saved();});
  await sheet('Movements');await check('Movements','F2',23);await sheet('Catalogue');
  await act('Undo catalogue row insertion',()=>history());
  await act('Reload inventory workbook',()=>reload('Movements'));
  await act('Change newly resolved order after reopen',()=>edit('C81','2'));await check('Movements','F81',23);
});

scenario('05-contacts','','',async({act,view,ui,fileInput,select,button,document,cell,check,history,reload,edit,findings}:any)=>{
  const before=await document();
  await act('Preview 60-row CSV contacts',()=>fileInput('contacts.csv','delimited-text-file-input'));
  await ui.wait(`!!document.querySelector('[data-testid="delimited-import-dialog"]')`);
  const bounds=await view.evaluate(`(()=>{const n=document.querySelector('[data-testid="delimited-import-all-text"]'),r=n.getBoundingClientRect();return {left:r.left,right:r.right,viewport:innerWidth,bodyScrollWidth:document.body.scrollWidth};})()`);
  expect(bounds.left).toBeGreaterThanOrEqual(0);expect(bounds.right).toBeLessThanOrEqual(bounds.viewport);
  findings.push({kind:'usability',name:'wide CSV preview',bounds});
  await Bun.write(resolve(output,'contacts-preview.png'),await view.screenshot({format:'png'}));
  expect(await view.evaluate(`document.querySelector('[data-testid="delimited-import-dialog"]').textContent.includes('00001')`)).toBe(true);
  await act('Choose Text for identifier and phone columns',async()=>{for(const c of [0,1,2,3,6])await select(`[data-testid="delimited-import-column-${c}"]`,'text');});
  await act('Page preview and preserve choices',async()=>{await view.click('[data-testid="delimited-import-next"]');await view.click('[data-testid="delimited-import-previous"]');});
  expect(await view.evaluate(`document.querySelector('[data-testid="delimited-import-column-0"]').value`)).toBe('text');
  await act('Cancel preview without importing',()=>button('Cancel'));expect(await document()).toEqual(before);
  await act('Reopen contacts CSV preview',()=>fileInput('contacts.csv','delimited-text-file-input'));
  await ui.wait(`!!document.querySelector('[data-testid="delimited-import-dialog"]')`);
  for(const c of [0,1,2,3,6])await select(`[data-testid="delimited-import-column-${c}"]`,'text');
  await act('Import mixed Automatic and Text columns',async()=>{await view.click('[data-testid="delimited-import-apply"]');await ui.saved();});
  await check('contacts','A2','00001');await check('contacts','B2','+441234560000');await check('contacts','C2','12345678901234500');
  await check('contacts','D2','=HYPERLINK("http://127.0.0.1:9/literal","Invoice")');await check('contacts','F2','one\ntwo');await check('contacts','H2',12.5);await check('contacts','I2',true);await check('contacts','G2','03/04/2026');
  expect((await cell('contacts','D2')).authored.content.kind).toBe('literal');
  await act('Undo contacts import',()=>history());await act('Redo contacts import',()=>history(true));
  await act('Import TSV with all columns as text',async()=>{await fileInput('contacts.tsv','delimited-text-file-input');await ui.wait(`!!document.querySelector('[data-testid="delimited-import-dialog"]')`);await view.click('[data-testid="delimited-import-all-text"]');await view.click('[data-testid="delimited-import-apply"]');await ui.saved();});
  const d=await document(),last=d.sheets[d.sheetOrder.at(-1)].name;await check(last,'H2','12.5');await check(last,'I2','TRUE');
  await act('Reload all-text contact list',()=>reload(last));
  await act('Edit literal contact after reopen',()=>edit('E2','Chloé 東京 updated'));await check(last,'E2','Chloé 東京 updated');
});

scenario('06-projects','people.xlsx','Projects',async({act,view,ui,check,edit,filter,history,reload,document,command,input,select,button}:any)=>{
  await check('Projects','I2',20);await check('Projects','J2',.5);
  await ui.goTo('C2');
  await act('Use imported status dropdown',async()=>{await view.click('[data-testid="workbook-validation-dropdown"]');await button('Done');await ui.saved();});await check('Projects','I2',21);
  await act('Update matching task progress',()=>edit('E2','1'));await check('Projects','J2',31/60);
  const color=await view.evaluate(`(()=>{const canvas=document.querySelector('[data-testid="grid-viewport-canvas"]'),scale=canvas.width/canvas.getBoundingClientRect().width;return Array.from(canvas.getContext('2d').getImageData(Math.round((50+4*124+10)*scale),Math.round((24+24+10)*scale),1,1).data).slice(0,3);})()`);
  expect(color).toEqual([204,255,204]);
  await Bun.write(resolve(output,'projects-conditional-format.png'),await view.screenshot({format:'png'}));
  await act('Update responsible owner',()=>edit('B2','Dina'));
  await act('Sort project statuses with row associations',async()=>{await view.click('[data-testid="workbook-table-filter-2"]');await view.click('[data-testid="workbook-table-sort-asc"]');await ui.saved();});
  const sorted=await document(),id=sorted.sheetOrder[0],records=sorted.sheets[id].cells;
  const taskRow=records.find((c:any)=>c.col===0&&c.data.content.value==='Task 001').row;
  expect(records.find((c:any)=>c.row===taskRow&&c.col===1).data.content.value).toBe('Dina');
  await act('Filter completed tasks',()=>filter(2,['Done']));await check('Projects','I2',21);
  await act('Undo task filter',()=>history());await act('Redo task filter',()=>history(true));
  await act('Reload filtered tracker and validation',()=>reload('Projects'));
  await act('Clear tracker filter for continued editing',()=>command('clear-filter','Clear filter'));
  await act('Add validation list to owner column',async()=>{await ui.goTo('B2:B61');await command('data-validation','Data validation');await ui.wait(`!!document.querySelector('[data-testid="data-validation-values-input"]')`);await input('[data-testid="data-validation-values-input"]','Amal\nBen\nChloé\nDina');await button('Apply');await ui.saved();});
  expect((await document()).sheets[id].conditionalFormats.length).toBe(1);
});

scenario('08-cleanup','people.xlsx','Cleanup',async({act,ui,view,check,edit,command,history,reload,input,button,document}:any)=>{
  await check('Cleanup','F2','Ali Person 0');await check('Cleanup','G2',12.5);await check('Cleanup','H2','user0@example.com');
  const before=await document();
  await act('Trim whitespace in messy names and emails',async()=>{await ui.goTo('B2:C61');await command('trim-whitespace','Trim whitespace');await ui.saved();});
  await check('Cleanup','B2','ALI Person 0');await check('Cleanup','C2','USER0@Example.COM');
  await act('Undo whitespace cleanup',()=>history());expect(await document()).toEqual(before);
  await act('Redo whitespace cleanup',()=>history(true));
  await act('Replace inconsistent email domain',async()=>{await view.press('h',{modifiers:['Meta']});await ui.wait(`!!document.querySelector('[data-testid="find-query-input"]')`);await input('[data-testid="find-query-input"]','Example.COM');await input('[data-testid="find-replacement-input"]','example.org');await button('Replace All');await button('Close');await ui.saved();});
  await check('Cleanup','H2','user0@example.org');
  await act('Undo replacement',()=>history());await check('Cleanup','H2','user0@example.com');
  await act('Convert numeric text deliberately with VALUE formula',()=>edit('D2',"'0012.75"));await check('Cleanup','G2',12.75);
  await act('Normalize date-like text explicitly',()=>edit('E2',"'2026-04-03"));
  await act('Remove duplicate contact IDs with selected columns',async()=>{await ui.goTo('A1:H61');await command('remove-duplicates','Remove duplicates');await ui.wait(`!!document.querySelector('[data-testid="workbook-remove-duplicates-dialog"]')`);const ids=await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-remove-duplicates-dialog"] input[type="checkbox"]')).map((n,i)=>({i,checked:n.checked,label:n.closest('label')?.textContent.trim()}))`);for(const x of ids as any[])if(x.checked&&x.label!=='ID'&&!x.label?.includes('header'))await view.click(`[data-testid="workbook-remove-duplicates-dialog"] fieldset > div.max-h-56 > label:nth-child(${x.i}) input`);await view.click('[data-testid="workbook-remove-duplicates-dialog"] button[type="submit"]');await ui.wait(`!!document.querySelector('[data-testid="workbook-remove-duplicates-dialog"] [role="status"]')`);await view.click('[data-testid="workbook-remove-duplicates-dialog"] button[type="submit"]');await ui.saved();});
  await act('Undo duplicate removal and restore formulas',()=>history());
  await act('Reload cleaned data and continue',()=>reload('Cleanup'));await check('Cleanup','G2',12.75);
});

scenario('09-analysis','analysis-padded.xlsx','Sales',async({act,ui,view,button,select,input,command,document,check,filter,edit,paste,sheet,history,reload}:any)=>{
  await act('Clear extent marker to leave empty tail rows',async()=>{await edit('J161','');await ui.goTo('A1');});
  await check('Sales','J2',4355.2);
  await act('Sort sales by Region',async()=>{await view.click('[data-testid="workbook-table-filter-1"]');await view.click('[data-testid="workbook-table-sort-asc"]');await ui.saved();});await check('Sales','B2','East');await check('Sales','A2','S0003');await check('Sales','F2',14.4);
  await act('Combine North and Paid filters',async()=>{await filter(1,['North']);await filter(6,['Paid']);});await check('Sales','J2',1110);
  const filtered=await document();
  await act('Undo combined second filter',()=>history());await act('Redo combined second filter',()=>history(true));expect(await document()).toEqual(filtered);
  await act('Clear filters before PivotTable source selection',()=>command('clear-filter','Clear filter'));
  await act('Create regional revenue PivotTable from 120 sales rows',async()=>{await ui.goTo('A1:H121');await button('Create PivotTable');await view.click('[role="dialog"] button[type="submit"]');await ui.wait(`!!document.querySelector('[data-testid="workbook-pivot-panel"]')`);await select('select[aria-label="Add to… Region"]','rows');await ui.saved();await select('select[aria-label="Add to… Revenue"]','values');await ui.saved();});
  const pivot=await document(),report=Object.values(pivot.pivotTables)[0] as any,pivotName=pivot.sheets[report.sheetId].name;
  expect(report).toBeDefined();
  const pivotTotal=async(expected:number)=>{const d=await document(),r=d.results.pivots[report.id].result;expect(r.cells.find((c:any)=>c.role==='grandTotal').value.value).toBeCloseTo(expected,7);};
  await pivotTotal(4355.2);
  await act('Change original sales source with manual pivot retained',async()=>{await sheet('Sales');await edit('D2','6');});
  await pivotTotal(4355.2);
  await act('Refresh pivot explicitly',async()=>{await sheet(pivotName);await ui.goTo('A1');await button('Refresh');await ui.saved();});
  await pivotTotal(4369.6);
  await act('Reload pivot with captured source',()=>reload(pivotName));
  await act('Insert new record above final imported row',async()=>{await sheet('Sales');await ui.goTo('A121');await command('insert-rows-above','Insert rows above');await ui.saved();});
  await act('Add sale using explicit row-insertion workaround',async()=>{await paste('A121','S0121\tNorth\tTea\t4\t9.25\t=D121*E121\tPaid\tOct');});
  await check('Sales','F121',37);
  await pivotTotal(4369.6);
  await act('Refresh pivot after source range grows through insertion',async()=>{await sheet(pivotName);await ui.goTo('A1');await button('Refresh');await ui.saved();});await pivotTotal(4406.6);
  await act('Create sales table for multi-column sorting',async()=>{await sheet('Sales');await ui.goTo('A1:H122');await button('Create table');await view.click('[role="dialog"] button[type="submit"]');await ui.saved();});
  await act('Sort table by Region and descending Quantity',async()=>{await ui.goTo('A2');const owner=await view.evaluate(`document.querySelector('[data-testid="workbook-table-controls"]')?.closest('[hidden]')?.closest('[role="toolbar"]')?.getAttribute('data-testid')`);if(owner)await view.click(`[data-testid="${owner}"] button[aria-label="More tools"]`);await view.click('[data-testid="workbook-table-controls"] summary');await button('Add Level');for(const [label,text]of [['Sort by 1','Region'],['Then by 2','Qty']]){const selector=`select[aria-label="${label}"]`,value=await view.evaluate(`Array.from(document.querySelector(${JSON.stringify(selector)}).options).find(o=>o.textContent.trim()===${JSON.stringify(text)}).value`);await select(selector,value);}await select('select[aria-label="Order 2"]','desc');await button('Sort');await ui.saved();});await check('Sales','B2','East');await check('Sales','D2',9);await check('Sales','A2','S0027');await check('Sales','F2',31.5);
});

scenario('18-boundary-safety','analysis.xlsx','Sales',async({act,ui,command,document,check,reload}:any)=>{
  const before=await document();await check('Sales','A121','S0120');await check('Sales','J2',4355.2);
  await act('Insert row above first sale in a full imported sheet',async()=>{await ui.goTo('A2');await command('insert-rows-above','Insert rows above');});
  const after=await document(),id=after.sheetOrder[0],ids=after.sheets[id].cells.filter((c:any)=>c.col===0&&c.row>0).map((c:any)=>c.data.content.value);
  expect(ids).toHaveLength(120);expect(ids.includes('S0120')).toBe(true);expect(after).toEqual(before);
  await ui.wait(`Array.from(document.querySelectorAll('[role="alert"]')).some(n=>n.textContent.includes('would discard existing cells at the end of the sheet'))`);
  await check('Sales','J2',4355.2);
  await act('Reload and retain every sale after rejected insertion',()=>reload('Sales'));expect(await document()).toEqual(before);
  await check('Sales','A121','S0120');
});

scenario('19-native-clipboard','','',async({act,view,ui,edit,check,document,findings}:any)=>{
  await act('Create disposable native clipboard marker',()=>edit('A1','cut marker'));
  await view.evaluate(`(()=>{window.__clipboardEvents=[];for(const type of ['keydown','copy','cut','paste'])document.addEventListener(type,e=>{const entry={type,key:e.key,trusted:e.isTrusted,target:e.target?.getAttribute('data-testid')};window.__clipboardEvents.push(entry);queueMicrotask(()=>entry.prevented=e.defaultPrevented);},true);})()`);
  const chord=async(key:string,command:string)=>{await view.cdp('Input.dispatchKeyEvent',{type:'keyDown',key,code:'Key'+key.toUpperCase(),modifiers:4,windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0),commands:[command]});await view.cdp('Input.dispatchKeyEvent',{type:'keyUp',key,code:'Key'+key.toUpperCase(),modifiers:4,windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0)});};
  await ui.goTo('A1');
  await act('Attempt native Cut and Paste using pointer destination',async()=>{await chord('x','Cut');const p=await ui.cellPoint(0,1);await view.click(p.x,p.y);await chord('v','Paste');await view.evaluate(`new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))`);await ui.saved();});
  const attempt=await document();findings.push({kind:'native-input probe',events:await view.evaluate('window.__clipboardEvents'),cells:attempt.sheets[attempt.sheetOrder[0]].cells});
  await check('Sheet1','B1','cut marker');
  await act('Use native Copy and Paste as a control',async()=>{await ui.goTo('B1');await chord('c','Copy');const p=await ui.cellPoint(0,3);await view.click(p.x,p.y);await chord('v','Paste');await ui.saved();});
  await check('Sheet1','D1','cut marker');await check('Sheet1','B1','cut marker');
  const control=await document();findings.push({kind:'copy-control',events:await view.evaluate('window.__clipboardEvents'),cells:control.sheets[control.sheetOrder[0]].cells});
});

scenario('10-charts','analysis.xlsx','Report',async({act,ui,view,button,command,edit,check,input,document,reload}:any)=>{
  await act('Create revenue chart from regional summary',async()=>{await ui.goTo('A1:B5');await button('Insert chart');await ui.wait(`!!document.querySelector('[data-testid="workbook-chart-object-1"]')`);await ui.saved();});
  await act('Rename summary category and verify chart label',()=>edit('A2','Northern'));await ui.wait(`document.querySelector('[data-testid="chart-category-object-1-0"]')?.textContent.trim()`,'Northern');
  await act('Restore category with summary recalculation',()=>edit('A2','North'));await check('Report','B2',1110);
  await act('Change chart source value',()=>edit('B2','1234.5'));await ui.wait(`document.querySelector('[data-testid="chart-bar-object-1-0-0"]')?.getAttribute('data-value')`,'1234.5');
  await act('Format summary as currency',async()=>{await ui.goTo('B2:B5');await command('format-number-currency','Currency');});
  await act('Align summary numbers right',()=>command('align-right','Align right'));
  await act('Wrap summary labels',async()=>{await ui.goTo('A1:A5');await command('wrap-wrap','Wrap');});
  await act('Unfreeze imported header',()=>command('view-unfreeze','Unfreeze'));
  await act('Freeze first row',()=>command('view-freeze-top-row','Freeze top row'));
  await act('Resize summary label column with pointer',async()=>{await ui.goTo('A1');const d=await document(),id=d.sheetOrder.find((id:string)=>d.sheets[id].name==='Report'),width=d.sheets[id].columnWidths[0];const p=await view.evaluate(`(()=>{const r=document.querySelector('[data-testid="grid-viewport-canvas"]').getBoundingClientRect();return {x:r.left+50+${width},y:r.top+12};})()`);await view.cdp('Input.dispatchMouseEvent',{type:'mousePressed',...p,button:'left',buttons:1,clickCount:1});await view.cdp('Input.dispatchMouseEvent',{type:'mouseMoved',x:p.x+40,y:p.y,button:'left',buttons:1});await view.cdp('Input.dispatchMouseEvent',{type:'mouseReleased',x:p.x+40,y:p.y,button:'left',buttons:0,clickCount:1});await ui.saved();expect((await document()).sheets[id].columnWidths[0]).toBe(width+40);});
  await act('Edit chart title',async()=>{await view.click('[data-testid="workbook-chart-object-1"]');const tab=await view.evaluate(`document.querySelector('[data-testid="chart-editor-title-input"]')?.closest('[data-chart-editor-tab-panel]')?.getAttribute('data-chart-editor-tab-panel')`);if(tab)await view.click(`[data-inspector-tab="${tab}"]`);await input('[data-testid="chart-editor-title-input"]','Regional revenue');await view.press('Tab');await ui.saved();});
  await act('Change chart source range',async()=>{await view.click('[data-inspector-tab="setup"]');await input('[data-testid="chart-editor-source-range-input"]','A1:B4');await view.press('Tab');await ui.saved();});
  await act('Reload chart and verify source remains numeric',()=>reload('Report'));await check('Report','B2',1234.5);
});

scenario('12-structure','operations.xlsx','Orders',async({act,ui,view,edit,copy,check,command,history,sheet,input,document,reload,findings}:any)=>{
  await act('Fill formulas down with absolute cross-sheet rate',async()=>{await ui.goTo('F2:H61');await view.press('d',{modifiers:['Control']});await ui.saved();});await check('Orders','H3',22.23);
  const before=await document();
  await act('Insert order row',async()=>{await ui.goTo('A2');await command('insert-rows-above','Insert row');await ui.saved();});await check('Orders','H3',10.2);
  await act('Insert order column',async()=>{await ui.goTo('C3');await command('insert-columns-left','Insert column');await ui.saved();});await check('Orders','I3',10.2);
  await act('Undo column insertion',()=>history());await act('Undo row insertion',()=>history());expect(await document()).toEqual(before);
  await act('Redo row insertion',()=>history(true));await act('Redo column insertion',()=>history(true));await check('Orders','I3',10.2);
  await act('Delete inserted column',async()=>{await ui.goTo('C3');await command('delete-columns','Delete columns');await ui.saved();});
  await act('Delete inserted row',async()=>{await ui.goTo('A2');await command('delete-rows','Delete rows');await ui.saved();});await check('Orders','H2',10.2);
  const rejectPartialMove=async(message:string)=>{
    const before=await document();
    const chord=async(key:string,command:string)=>{const event={key,code:'Key'+key.toUpperCase(),modifiers:4,windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0)};await view.cdp('Input.dispatchKeyEvent',{type:'keyDown',...event,commands:[command]});await view.cdp('Input.dispatchKeyEvent',{type:'keyUp',...event});};
    await ui.goTo('F2:H2');await chord('x','Cut');await ui.goTo('F4');await chord('v','Paste');
    await ui.wait(`Array.from(document.querySelectorAll('[role="alert"]')).map(n=>n.textContent)`,[message]);
    expect(await document()).toEqual(before);
  };
  await act('Reject partial move with filter-region recovery',()=>rejectPartialMove('Cannot move cells from a worksheet filter region. Remove the worksheet filter region, then cut the range again. Other move restrictions may still apply.'));
  await act('Remove worksheet filter region before cutting again',()=>command('clear-filter','Clear filter'));
  await act('Reject recut partial move with formula-reference recovery',()=>rejectPartialMove('Cannot move cells because a formula range reference partially intersects the moved range or cannot be safely updated. Where possible, move the complete referenced range together. Other move restrictions may still apply.'));
  findings.push({kind:'unsupported combination',name:'partial range move inside filter or aggregate reference',expected:'Move three invoice calculation cells',actual:'Native Cut/Paste explains filter-region removal and recutting, then complete-reference recovery where possible; both partial moves leave the document unchanged. Historical generic retry was not reproduced at 3840a852.',workaround:'Remove the worksheet filter region, cut again, and where possible move the complete referenced calculation block; other restrictions may still apply'});
  await act('Cut and move full referenced calculation block',()=>copy('F2:H62','N2',true));await check('Orders','P2',10.2);await check('Orders','L2',3850.53);
  await act('Undo range move',()=>history());await check('Orders','H2',10.2);
  await act('Rename referenced Rates sheet',async()=>{await sheet('Rates');await view.click('[role="tab"][aria-selected="true"]',{clickCount:2});await input('input[aria-label="Rename sheet"]','Tax Rates');await view.press('Enter');await ui.saved();await sheet('Orders');});await check('Orders','H2',10.2);
  await act('Reload structurally edited invoices',()=>reload('Orders'));
  await act('Edit renamed-sheet tax dependency after reopen',async()=>{await sheet('Tax Rates');await edit('B2','0.25');await sheet('Orders');});await check('Orders','H2',10.625);
});

scenario('13-lifecycle','operations.xlsx','Orders',async({act,ui,view,edit,check,command,fileInput,sheet,document,button,input,select,downloadDir}:any)=>{
  const original=await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
  await act('Edit invoice before native save',()=>edit('C2','4'));await check('Orders','H2',40.8);
  const download=async(name:string)=>{const path=resolve(downloadDir,name),deadline=Date.now()+10000;while(!await Bun.file(path).exists()&&Date.now()<deadline)await Bun.sleep(50);expect(await Bun.file(path).exists()).toBe(true);return path;};
  await act('Download native workbook',()=>command('file-save-copy','Save copy'));const native=await download('operations.msheet');
  await act('Create new workbook and switch context',async()=>{await command('file-new-workbook','New workbook');await ui.saved();});
  await act('Open actual native download',async()=>{await fileInput(native);await ui.saved();await sheet('Orders');});await check('Orders','H2',40.8);
  await act('Edit native reopened workbook',()=>edit('C2','5'));await check('Orders','H2',51);
  await act('Download XLSX workbook',()=>command('file-download-xlsx','XLSX'));const xlsx=await download('operations.xlsx');
  await act('Open actual XLSX download',async()=>{await fileInput(xlsx);await ui.saved();await sheet('Orders');});await check('Orders','H2',51);
  await act('Edit XLSX reopened workbook',()=>edit('C2','6'));await check('Orders','H2',61.2);
  await act('Download active invoice sheet as CSV',()=>command('file-export-csv','CSV'));const csv=await download('Orders.csv');
  await act('Reimport exported CSV with deliberate Text IDs',async()=>{await fileInput(csv,'delimited-text-file-input');await ui.wait(`!!document.querySelector('[data-testid="delimited-import-dialog"]')`);await select('[data-testid="delimited-import-column-0"]','text');await view.click('[data-testid="delimited-import-apply"]');await ui.saved();});
  await act('Reload browser with imported and calculated sheets',async()=>{const before=await document();await view.reload();await ui.saved();expect(await document()).toEqual(before);await sheet('Orders');});
  await act('Open workbook library',()=>command('file-workbooks','Workbooks'));
  await ui.wait(`!!document.querySelector('[data-testid="workbook-library"]')`);
  await act('Reopen original invoice workbook from library',async()=>{const p=await view.evaluate(`(()=>{const n=[...document.querySelector('[data-workbook-id="${original}"]').querySelectorAll('button')].find(n=>n.textContent.trim()==='Open');n.scrollIntoView({block:'center'});const r=n.getBoundingClientRect();return{x:r.left+r.width/2,y:r.top+r.height/2};})()`);await view.click(p.x,p.y);await ui.wait(`!document.querySelector('[data-testid="workbook-library"]')`);await sheet('Orders');});await check('Orders','H2',40.8);
  await act('Edit dependency after library reopen',()=>edit('C2','7'));await check('Orders','H2',71.4);
});

scenario('16-google-sheets','','',async({act,ui,fileInput,check,edit,command,sheet,downloadDir}:any)=>{
  await act('Open actual Google Sheets-exported corpus fixture',async()=>{await fileInput(resolve(root,'packages/xlsx/test-data/xlsx-corpus/google-sheets/class-data.xlsx'));await ui.saved();await sheet('Class Data');});
  await check('Class Data','A2','Alexandra');await check('Class Data','F2','Drama Club');
  await act('Edit student from Sheets export',()=>edit('A2','Alexandra updated'));
  await act('Add summary formula to imported Sheets data',()=>edit('H2','=COUNTIF(B2:B31,"Female")'));await check('Class Data','H2',15);
  await act('Download edited Sheets-origin workbook as XLSX',()=>command('file-download-xlsx','XLSX'));
  const path=resolve(downloadDir,'class-data.xlsx'),deadline=Date.now()+10000;while(!await Bun.file(path).exists()&&Date.now()<deadline)await Bun.sleep(50);
  await act('Reopen downloaded Sheets-origin XLSX',async()=>{await fileInput(path);await sheet('Class Data');});await check('Class Data','A2','Alexandra updated');await check('Class Data','H2',15);
  await act('Continue editing after XLSX reopen',()=>edit('B2','Male'));await check('Class Data','H2',14);
});

for(const width of [1440,900])scenario('14-navigation-'+width,'operations.xlsx','Budget',async({act,ui,view,edit,check,paste,copy,history,command,button,input}:any)=>{
  await act('Pointer-select a transaction cell',async()=>{const p=await ui.cellPoint(1,0);await view.click(p.x,p.y);await ui.value('TX0001');});
  await act('Keyboard move across transaction fields',async()=>{await view.press('ArrowRight');await ui.value('Jan');await view.press('ArrowDown');await ui.value('Feb');});
  await act('Navigate to distant populated row',()=>ui.goTo('E60'));
  await act('Edit and cancel formula-bar draft',async()=>{await ui.goTo('E2');await input(ui.formula,'999');await view.press('Escape');});await check('Budget','E2',12.5);
  await act('Commit formula-bar edit with Enter',()=>edit('E2','26.75'));await check('Budget','J8',1936.27);
  await act('Copy transaction note using keyboard clipboard',()=>copy('G13','G3'));
  await act('Select and fill a range using name box',async()=>{await ui.goTo('G2:G5');await view.press('d',{modifiers:['Control']});await ui.saved();});
  await act('Undo note range fill',()=>history());await act('Redo note range fill',()=>history(true));
  await act('Open and cancel validation dialog with focus return',async()=>{await command('data-validation','Data validation');await button('Cancel');await ui.wait(`document.activeElement?.getAttribute('data-testid')`,'workbook-grid');});
  await act('Scroll transaction list',async()=>{await ui.goTo('A1');const p=await ui.cellPoint(4,2);await view.click(p.x,p.y);await view.scroll(0,700);});
  await act('Continue editing after scroll and dialog',()=>edit('E61','61.25'));await check('Budget','E61',61.25);
},width);

scenario('07-timesheets','people.xlsx','Timesheets',async({act,check,edit,command,ui,view,history,reload}:any)=>{
  await check('Timesheets','E2',8);await check('Timesheets','G2',200);await check('Timesheets','J2',451);
  await act('Extend overnight shift to 07:00',()=>edit('D2','07:00'));await check('Timesheets','E2',9);await check('Timesheets','G2',225);
  await act('Change hourly rate',()=>edit('F2','32.5'));await check('Timesheets','G2',292.5);
  await act('Move date across month boundary',()=>edit('A2','2026-11-01'));
  await act('Format pay as currency',async()=>{await ui.goTo('G2:G61');await command('format-number-currency','Currency');});
  await act('Undo currency format',()=>history());await act('Redo currency format',()=>history(true));
  await act('Reload timesheets',()=>reload('Timesheets'));await check('Timesheets','J2',452);
  await act('Correct end time after reopen',()=>edit('D2','06:30'));await check('Timesheets','G2',276.25);
});

scenario('11-dynamic-reports','analysis.xlsx','Report',async({act,check,edit,history,reload,sheet}:any)=>{
  await check('Report','B2',1110);await check('Report','H2',4355.2);await check('Report','A16','S0001');await check('Report','A9','East');
  await act('Change report region',()=>edit('D2','South'));await check('Report','A16','S0002');
  await act('Exercise empty report matches',()=>edit('D2','Nowhere'));await check('Report','A16','No matches');
  await act('Obstruct future spill',()=>edit('B17','Obstruction'));
  await act('Restore region with blocked spill',()=>edit('D2','North'));await check('Report','A16','#SPILL!');
  await act('Clear spill obstruction',()=>edit('B17',''));await check('Report','A16','S0001');
  await act('Switch IF dependency branch',()=>edit('D3','FALSE'));await check('Report','H2',591);await check('Report','H3',1182);
  await sheet('Sales');await act('Change inactive branch price',()=>edit('E2','7'));await sheet('Report');await check('Report','H2',591);
  await act('Switch IF back to revenue',()=>edit('D3','TRUE'));await check('Report','H2',4358.7);await check('Report','H3',8717.4);
  await act('Undo branch switch',()=>history());await act('Redo branch switch',()=>history(true));
  await act('Reload dynamic report',()=>reload('Report'));
  await act('Change live source after reopen',async()=>{await sheet('Sales');await edit('D2','3');await sheet('Report');});await check('Report','H2',4372.7);
});
