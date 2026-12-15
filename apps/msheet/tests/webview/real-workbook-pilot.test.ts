import {test, expect} from 'bun:test';
import {resolve} from 'node:path';
import {mkdir, readdir, rm} from 'node:fs/promises';
import {nativeWorkbookBrowser} from './native-browser';

// Opt-in rehearsal with unmodified public operational files, never synthetic fallbacks.
// See the existing practical assessment for provenance, task cards and limitations.
const root = resolve(import.meta.dir, '../../../..');
const output = resolve(root, '.tmp/real-workbook-pilot');
const enabled = process.env.MSHEET_REAL_WORKBOOK_PILOT === '1';
const allNames = ['foxton-budget', 'stanton-monitoring', 'reigate-assets'];
const selectedName = process.env.MSHEET_REAL_WORKBOOK_NAME;
if (selectedName && !allNames.includes(selectedName)) throw Error('Unknown real workbook: '+selectedName);
const names = selectedName ? [selectedName] : allNames;
const revision = enabled ? Bun.spawnSync(['git','rev-parse','HEAD'], {cwd:root}).stdout.toString().trim() : '';

for (const name of names) (enabled ? test : test.skip)(name, async () => {
  const reference = (await Bun.file(resolve(output, 'reference.json')).json())[name];
  const downloadDir = resolve(output, name+'-downloads');
  await rm(downloadDir, {recursive:true, force:true});
  await mkdir(downloadDir, {recursive:true});
  const {startCompiledWorkbookServer} = await import('./compiled-workbook-server');
  const server = await startCompiledWorkbookServer();
  await using view = new Bun.WebView({width:1440, height:900, backend:{type:'chrome', url:false}, dataStore:'ephemeral'});
  const evidence: any = {name, revision, sourceSha256:reference.sha256, tasks:[], stages:[], observations:[]};
  let ui: Awaited<ReturnType<typeof nativeWorkbookBrowser>>;
  try {
    ui = await nativeWorkbookBrowser(view, server.origin);
    evidence.browser = await view.cdp('Browser.getVersion');
    await view.cdp('Browser.setDownloadBehavior', {behavior:'allow',downloadPath:downloadDir});
    const notice = () => view.evaluate(`({warnings:document.querySelector('[data-testid="workbook-file-warnings"]')?.textContent??'',alerts:[...document.querySelectorAll('[role="alert"]')].map(n=>n.textContent)})`);
    const open = async (path:string) => {
      const previous = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId`);
      const {root} = await view.cdp('DOM.getDocument');
      const {nodeId} = await view.cdp('DOM.querySelector',{nodeId:root.nodeId,selector:'[data-testid="workbook-open-file"]'});
      await view.cdp('DOM.setFileInputFiles',{nodeId,files:[path]});
      await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId!==${JSON.stringify(previous)}`);
      await ui.saved(); evidence.stages.push({stage:'open',path,notice:await notice()});
    };
    const sheet = async (name:string) => {
      const id = await view.evaluate(`Array.from(document.querySelectorAll('[role="tab"]')).find(n=>n.textContent.trim()===${JSON.stringify(name)})?.getAttribute('data-sheet-id')`);
      expect(typeof id).toBe('string');
      await view.click(`[role="tab"][data-sheet-id="${id}"]`); await ui.saved();
    };
    const input = async (selector:string,text:string) => {
      await view.click(selector);
      await view.cdp('Input.dispatchKeyEvent',{type:'keyDown',key:'a',code:'KeyA',modifiers:4,commands:['SelectAll']});
      await view.cdp('Input.dispatchKeyEvent',{type:'keyUp',key:'a',code:'KeyA',modifiers:4});
      await view.type(text);
    };
    const edit = async (ref:string,text:string) => {
      await ui.goTo(ref); await input(ui.formula,text); await view.press('Enter'); await ui.saved();
    };
    const command = async (id:string,query:string) => {
      await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
      await input('[data-testid="command-finder-input"]',query);
      await ui.wait(`!!document.querySelector('[role="option"][data-command-id="${id}"]:not(:disabled)')`);
      await view.click(`[role="option"][data-command-id="${id}"]`);
      await ui.wait(`!document.querySelector('[data-testid="command-finder-layer"]')`); await ui.saved();
    };
    const readCell = (doc:any, sheetName:string, ref:string) => {
      const id=doc.sheetOrder.find((id:string)=>doc.sheets[id].name===sheetName);
      const [,letters,rs]=/^([A-Z]+)(\d+)$/.exec(ref)!;
      const row=Number(rs)-1,col=[...letters].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0)-1;
      const authored=doc.sheets[id].cells.find((c:any)=>c.row===row&&c.col===col)?.data;
      const value=doc.results.cells[id]?.find((c:any)=>c.row===row&&c.col===col)?.data.value??authored?.content?.value;
      return {authored,value:value&&typeof value==='object'&&'value' in value?value.value:value};
    };
    const check = async (sheetName:string,ref:string,expected:any) => {
      const {value}=readCell(await ui.document(),sheetName,ref);
      if(typeof expected==='number') expect(value).toBeCloseTo(expected,7); else expect(value).toEqual(expected);
    };
    const compareOriginal = async (stage:string) => {
      const doc=await ui.document(), mismatches:any[]=[];
      expect(doc.sheetOrder.map((id:string)=>doc.sheets[id].name)).toEqual(reference.sheets.map((s:any)=>s.name));
      for(const s of reference.sheets) for(const c of s.cells) {
        const actual=readCell(doc,s.name,c.ref);
        const same=typeof c.value==='number'?typeof actual.value==='number'&&Math.abs(actual.value-c.value)<1e-7:JSON.stringify(actual.value)===JSON.stringify(c.value);
        if(!same || (c.formula && actual.authored?.content?.formula!==c.formula)) mismatches.push({sheet:s.name,ref:c.ref,expected:c,actual});
      }
      evidence.stages.push({stage,checkedCells:reference.sheets.reduce((n:number,s:any)=>n+s.cells.length,0),mismatches});
      await Bun.write(resolve(output,name+'-'+stage+'.document.json'),JSON.stringify(doc));
      return mismatches;
    };
    const task = async (goal:string,run:()=>Promise<void>,outcome='completed independently') => {
      await run(); evidence.tasks.push({goal,outcome,evidence:'automation'}); console.log(name+': '+goal+' — '+outcome);
    };
    const download = async (extension:string,id:string,query:string) => {
      await command(id,query);
      const deadline=Date.now()+10000;
      let files:string[]=[];
      do {files=(await readdir(downloadDir)).filter(n=>n.endsWith(extension));if(files.length)break;await Bun.sleep(50);}while(Date.now()<deadline);
      expect(files).toHaveLength(1);
      evidence.stages.push({stage:'export '+extension,notice:await notice()});
      return resolve(downloadDir,files[0]);
    };
    const source = name==='stanton-monitoring'
      ? resolve(root,'packages/workbook-xlsx/test-data/quarterly-report/stanton-q1-original.xlsx')
      : resolve(output,'originals',name+'.xlsx');
    if(name==='stanton-monitoring') expect(new Bun.CryptoHasher('sha256').update(await Bun.file(source).arrayBuffer()).digest('hex'))
      .toBe('e9fda8ea7eee1afbb11295492a4c332cafe75fea12c0091416750d6dde2bcad9');
    const checkReport = async (stage:string) => {
      if(name!=='stanton-monitoring') return;
      const doc=await ui.document(), cells=doc.sheets[doc.sheetOrder[0]].cells;
      expect(doc.sheetOrder).toHaveLength(1);
      expect(cells).toHaveLength(1399);
      expect(cells.filter((cell:any)=>cell.data.content?.kind==='formula')).toHaveLength(178);
      for(const ref of ['C5','E6']) {
        const {authored}=readCell(doc,'Sheet1',ref);
        expect(authored.format.textColor).toEqual({kind:'theme',slot:'dk1'});
        expect(authored.format.bgColor).toBeUndefined();
      }
      const formatted=cells.filter((cell:any)=>cell.col===16&&cell.row>=20&&cell.row<=52);
      expect(formatted).toHaveLength(33);
      for(const cell of formatted) expect(cell.data.format.displayFormat).toBe('#,##0.00_ ;[Red]\\-#,##0.00\\ ');
      await ui.goTo('C5');
      await Bun.write(resolve(output,name+'-'+stage+'-colors.png'),await view.screenshot({format:'png'}));
    };
    await open(source);
    await checkReport('import');
    const mismatches=await compareOriginal('import');
    evidence.observations.push({kind:'source-cache comparison',count:mismatches.length});
    const workingSheet=name==='foxton-budget'?'Budget Calc':name==='stanton-monitoring'?'Sheet1':'Asset Register Dataset November';
    await sheet(workingSheet);
    await Bun.write(resolve(output,name+'-opened.png'),await view.screenshot({format:'png'}));
    if(name==='stanton-monitoring') {
      await ui.goTo('A5');
      await Bun.write(resolve(output,name+'-labels.png'),await view.screenshot({format:'png'}));
      const {authored}=readCell(await ui.document(),workingSheet,'C5');
      evidence.observations.push({kind:'report contrast',cell:'C5',expectedFromExcel:'#000000',actual:authored.format?.textColor});
      evidence.tasks.push({goal:'Read the quarterly report amounts directly in the grid',outcome:'needs visual inspection',evidence:'agent screenshot inspection plus Excel source font probe'});
    }
    // Stop a suspect route before making edits, leaving the original untouched.
    expect(mismatches).toHaveLength(0);
    if(name==='foxton-budget') {
      await check(workingSheet,'E55',11035.75);
      await task('Budget for grass cutting at 2350 and reserve at 5000; verify required precept',async()=>{
        await edit('E11','2350'); await edit('E52','5000');
        await check(workingSheet,'E33',20775); await check(workingSheet,'E55',11785.75);
      });
    } else if(name==='stanton-monitoring') {
      await task('Record June bank interest of 225.68 and verify actual and annual variance',async()=>{
        await edit('E6','225.68'); await check(workingSheet,'O6',225.68); await check(workingSheet,'Q6',-296.49);
      });
      await task('Reduce July PSDF forecast to 1600 and verify remaining forecast and variance',async()=>{
        await edit('F7','1600'); await check(workingSheet,'P7',15200); await check(workingSheet,'Q7',-4111.07);
      });
    } else {
      await task('Update asset A00001 occupancy flag to N while preserving its numeric UPRN and text asset ID',async()=>{
        await edit('M2','N'); await check(workingSheet,'A2',68170412); await check(workingSheet,'B2','A00001'); await check(workingSheet,'M2','N');
      });
      await task('Prepare a count of catalogue assets in Banstead',async()=>{
        await edit('W1','Banstead assets'); await edit('W2','=COUNTIF(H2:H482,"Banstead")'); await check(workingSheet,'W2',74);
      });
      await task('Make space for a new catalogue record above the second asset',async()=>{
        const before=await ui.document(); await ui.goTo('A3'); await command('insert-rows-above','Insert rows above');
        const after=await ui.document(), id=after.sheetOrder[0];
        expect(after.sheets[id].gridRows).toBe(484);
        await check(workingSheet,'A484','Returned 474 rows (from 1 to 474) of 556 rows.');
        await check(workingSheet,'W2',74);
        expect(readCell(after,workingSheet,'W2').authored.content.formula).toBe('=COUNTIF(H2:H483,"Banstead")');
        const originals=before.sheets[id].cells.filter((c:any)=>c.col===1&&c.row>0).sort((a:any,b:any)=>a.row-b.row);
        expect(originals).toHaveLength(474);
        expect(after.sheets[id].cells.filter((c:any)=>c.col===1&&c.row>0).sort((a:any,b:any)=>a.row-b.row).map((c:any)=>c.data.content)).toEqual(originals.map((c:any)=>c.data.content));
        await view.click('button[aria-label="Undo"]'); await ui.saved(); expect(await ui.document()).toEqual(before);
        await view.click('button[aria-label="Redo"]'); await ui.saved(); expect(await ui.document()).toEqual(after);
        for(const [ref,input] of [['A3','777000001'],['B3','MSHEET-PILOT'],['C3','Pilot test asset'],['H3','Banstead']]) await edit(ref,input);
        await check(workingSheet,'W2',75);
      });
    }
    await task('Save a native copy, reopen it, and retain all workbook state',async()=>{
      const before=await ui.document();
      const path=await download('.msheet','file-save-copy','Save copy');
      await open(path); expect(await ui.document()).toEqual(before); await sheet(workingSheet);
      await checkReport('native');
      if(name==='reigate-assets') {await edit('H3','Redhill'); await check(workingSheet,'W2',74);}
    });
    await task('Export XLSX, reopen, and continue the ordinary task',async()=>{
      const before=await ui.document(), path=await download('.xlsx','file-download-xlsx','XLSX');
      await open(path); await sheet(workingSheet);
      await checkReport('xlsx');
      const after=await ui.document();
      // Every authored cell content and calculated scalar, across every sheet.
      for(const id of before.sheetOrder) {
        const s=before.sheets[id];
        for(const c of s.cells) if(c.data.content) {
          const letters=(n:number):string=>n<26?String.fromCharCode(65+n):letters(Math.floor(n/26)-1)+String.fromCharCode(65+n%26);
          const ref=letters(c.col)+(c.row+1), actual=readCell(after,s.name,ref);
          expect(actual.authored?.content.kind).toEqual(c.data.content.kind);
          if(c.data.content.kind==='formula') expect(actual.authored.content.formula).toEqual(c.data.content.formula);
          const expected=readCell(before,s.name,ref).value;
          if(typeof expected==='number') expect(actual.value).toBeCloseTo(expected,7); else expect(actual.value).toEqual(expected);
        }
      }
      if(name==='foxton-budget') {await edit('E52','5100'); await check(workingSheet,'E55',11885.75);}
      else if(name==='stanton-monitoring') {await edit('F7','1500'); await check(workingSheet,'P7',15100); await check(workingSheet,'Q7',-4211.07);}
      else {await edit('H3','Banstead'); await check(workingSheet,'W2',75);}
    });
    const final=await ui.document();
    await view.reload(); await ui.saved(); expect(await ui.document()).toEqual(final); await sheet(workingSheet);
    await checkReport('reload');
    evidence.stages.push({stage:'browser reload',outcome:'exact native document preserved'});
    await Bun.write(resolve(output,name+'-final.document.json'),JSON.stringify(final));
    await Bun.write(resolve(output,name+'-final.png'),await view.screenshot({format:'png'}));
    evidence.outcome='executed';
  } catch(error) {
    evidence.error=String(error); evidence.outcome='route stopped';
    try {
      await Bun.write(resolve(output,name+'-failure.png'),await view.screenshot({format:'png'}));
      await Bun.write(resolve(output,name+'-failure.html'),String(await view.evaluate('document.body.outerHTML')));
    } catch (captureError) { evidence.captureError=String(captureError); }
    throw error;
  } finally {
    await Bun.write(resolve(output,name+'.evidence.json'),JSON.stringify(evidence,null,2));
    server.server.stop(true);
  }
},180000);
