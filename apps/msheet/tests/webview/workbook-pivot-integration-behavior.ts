import {expect} from "bun:test";
import {dragPivotField, openPivotBrowser, plainPivotValue as plain} from "./workbook-pivot-browser";
import {clickWorkbookCell} from "./workbook-context-menu-behavior";

export async function exercisePivotFormulaReference(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view, origin);
  await ui.paste("Region\tSales\nNorth\t10\nSouth\t20"); await ui.goTo("A1:B3"); await ui.create();
  const before = await ui.document(), report = Object.values(before.pivotTables)[0]!;
  await ui.goTo("F1"); await view.click(ui.formula); await view.type("="); await ui.value("=");
  await clickWorkbookCell(view, 1, 1);
  const generated = '=GETPIVOTDATA("Sum of Sales",$A$1,"Region","North")';
  await ui.value(generated); expect(await ui.document()).toEqual(before);
  await ui.key("Enter"); await ui.saved();
  const after = await ui.document();
  expect(await ui.read(snapshot => {const cell = snapshot.cell(report.sheetId,{row:0,col:5}); return {input:cell?.input,value:plain(cell?.value)};}))
    .toEqual({input:generated,value:10});
  await ui.history(before,after); await ui.reload(); await ui.goTo("F1"); await ui.value(generated);
}


async function insertFilterObject(view: Bun.WebView, ui: Awaited<ReturnType<typeof openPivotBrowser>>, fieldId: string, timeline = false) {
  const details = '[data-testid="workbook-insert-slicer"]';
  await view.evaluate(`document.querySelector('${details} summary').scrollIntoView({block:'center'})`); await view.click(`${details} summary`);
  const button = `[data-testid="workbook-insert-${timeline ? 'timeline' : 'slicer'}-${fieldId}"]`;
  await ui.wait(`!!document.querySelector('${button}')`); await view.click(button); await ui.saved();
  const document = await ui.document(), object = Object.values(document.sheetObjects).find(object => object.kind === 'slicer')!;
  expect(object).toBeDefined(); return {object, root:`[data-testid="workbook-slicer-${object.id}"]`, document};
}
export async function exerciseFloatingPivotSlicer(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view,origin);
  await ui.paste("Region\tProduct\tSales\nEast\tApples\t10\nEast\tPears\t20\nWest\tApples\t5"); await ui.goTo('A1:C4'); await ui.create();
  const initial = await ui.document(), report = Object.values(initial.pivotTables)[0]!;
  const {object,root,document:before} = await insertFilterObject(view,ui,report.definition.rowFieldIds[0]);
  expect(await view.evaluate(`(() => {const object=document.querySelector('${root}'), rect=object.getBoundingClientRect(), grid=document.querySelector('${ui.grid}').getBoundingClientRect(); return {
    members:object.querySelectorAll('button[aria-pressed]').length, pointerEvents:getComputedStyle(object).pointerEvents, visible:rect.right>grid.left && rect.left<grid.right,
    width:Math.round(rect.width), summary:object.textContent.includes('All items')};})()`)).toEqual({members:2,pointerEvents:'auto',visible:true,width:230,summary:true});
  await view.evaluate(`Array.from(document.querySelector('${root}').querySelectorAll('button')).find(button=>button.textContent.trim()==='East').focus()`);
  await ui.key('Delete'); await ui.key('Backspace');
  expect(await ui.document()).toEqual(before);
  expect(await view.evaluate(`!!document.querySelector('${root}')`)).toBe(true);
  await view.evaluate(`Array.from(document.querySelector('${root}').querySelectorAll('button')).find(button=>button.textContent.trim()==='East').dispatchEvent(new MouseEvent('click',{bubbles:true,cancelable:true,ctrlKey:true}))`);
  await ui.wait(`document.querySelector('${root}').textContent.includes('1 of 2 selected')`); await ui.saved();
  const filtered = await ui.document();
  expect(filtered.pivotTables[report.id].definition.filters).toMatchObject([{kind:'slicerItems',items:['West']}]);
  expect(await ui.read(snapshot=>snapshot.slicerMembers(object.id)!.members.filter(member=>member.selected).map(member=>member.value))).toEqual(['West']);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-slicer-connection-${report.id}"]').checked`)).toBe(true);
  await ui.history(before,filtered); await ui.reload();
  await view.click(`${root} button[aria-label="Clear slicer filter"]`); await ui.saved();
  expect((await ui.document()).pivotTables[report.id].definition.filters).toEqual([]);
  await ui.wait(`document.querySelector('${root}').textContent.includes('All items')`);
  await ui.reload();
}
export async function exerciseFloatingPivotTimeline(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view,origin);
  await ui.paste("Date\tProduct\tSales\n2024-01-05\tApples\t10\n2024-02-10\tPears\t20\n2024-04-02\tApples\t30\n2025-01-10\tPears\t40");
  await ui.goTo('A2:A5');
  await view.click('[data-testid="workbook-number-format"]'); await view.evaluate(`document.querySelector('[role="menu"][aria-label="Number format options"] [role="menuitem"]').scrollIntoView({block: 'nearest'})`); await view.click('[role="menu"][aria-label="Number format options"] [role="menuitem"]');
  await ui.input('[data-testid="workbook-number-format-pattern"]','yyyy-mm-dd');
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-number-format-preview"]').textContent`)).toBe('2024-01-05');
  await ui.button('Apply','[data-testid="workbook-custom-number-format"]'); await ui.saved();
  await ui.goTo('A1:C5'); await ui.create();
  const report = Object.values((await ui.document()).pivotTables)[0]!;
  await ui.goTo('A1:D12');
  const displayed = await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), data = new DataTransfer();
    grid.focus(); grid.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:data})); return data.getData('text/plain');})()`);
  for (const date of ['2024-01-05','2024-02-10','2024-04-02','2025-01-10']) expect(displayed).toContain(date);
  await ui.goTo('A1');
  const {object,root,document:before} = await insertFilterObject(view,ui,report.definition.rowFieldIds[0],true);
  expect(await view.evaluate(`(() => {const object=document.querySelector('${root}'), rect=object.getBoundingClientRect(), grid=document.querySelector('${ui.grid}').getBoundingClientRect(); return {
    buckets:object.querySelectorAll('[data-testid^="workbook-timeline-bucket-"]').length, level:object.querySelector('select').value,
    pointerEvents:getComputedStyle(object).pointerEvents,visible:rect.right>grid.left && rect.left<grid.right,wide:rect.width>=400};})()`)).toEqual({buckets:4,level:'month',pointerEvents:'auto',visible:true,wide:true});
  await view.click('[data-testid="workbook-timeline-bucket-month:2024-04"]'); await ui.saved();
  const single = await ui.document(); expect(single.sheetObjects[object.id].slicer.selectedMemberKeys).toHaveLength(1);
  await ui.wait(`document.querySelector('${root}').textContent.includes('1 of 4 selected')`);
  expect(await view.evaluate(`Array.from(document.querySelector('${root}').querySelectorAll('[data-testid^="workbook-timeline-bucket-"][aria-pressed="true"]')).map(button=>button.dataset.testid)`)).toEqual(['workbook-timeline-bucket-month:2024-04']);
  await view.evaluate(`document.querySelector('[data-testid="workbook-timeline-bucket-month:2025-01"]').dispatchEvent(new MouseEvent('click',{bubbles:true,cancelable:true,shiftKey:true}))`); await ui.saved();
  const range = await ui.document(); expect(range.sheetObjects[object.id].slicer.selectedMemberKeys).toHaveLength(2);
  expect(await view.evaluate(`Array.from(document.querySelector('${root}').querySelectorAll('[data-testid^="workbook-timeline-bucket-"][aria-pressed="true"]')).map(button=>button.dataset.testid)`)).toEqual(['workbook-timeline-bucket-month:2024-04','workbook-timeline-bucket-month:2025-01']);
  await ui.history(single,range); await ui.select(`${root} select`,'year');
  expect(await view.evaluate(`({buckets:document.querySelector('${root}').querySelectorAll('[data-testid^="workbook-timeline-bucket-"]').length,level:document.querySelector('${root} select').value})`)).toEqual({buckets:2,level:'year'});
  await view.click(`${root} button[aria-label="Clear slicer filter"]`); await ui.saved();
  expect((await ui.document()).pivotTables[report.id].definition.filters).toEqual([]); await ui.wait(`document.querySelector('${root}').textContent.includes('All items')`);
  await ui.reload(); expect(before.sheetObjects[object.id].slicer.presentation).toBe('timeline');
}


export async function exerciseSynchronizedPivotChart(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view,origin);
  await ui.paste("Region\tProduct\tSales\nEast\tApples\t10\nEast\tPears\t20\nWest\tApples\t5"); await ui.goTo('A1:C4'); await ui.create();
  const report = Object.values((await ui.document()).pivotTables)[0]!, product = report.definition.rowFieldIds[1];
  await ui.button('Remove Product',`[data-testid="workbook-pivot-item-${product}"]`); await ui.saved();
  await ui.button('Insert PivotChart','[data-testid="workbook-pivot-panel"]'); await ui.saved();
  const created = await ui.document(), object = Object.values(created.sheetObjects).find(object=>object.kind==='chart')!;
  expect(object.chart?.pivotChart).toBe(true);
  const root=`[data-testid="workbook-chart-${object.id}"]`, fields=`[data-testid="pivot-chart-fields-${object.id}"]`;
  const data = () => ui.read(snapshot=>{const chart=snapshot.chartData(object.id)!;return {categories:chart.categories.map(category=>category.text),
    series:chart.series.map(series=>({name:series.name,values:series.points.map(point=>point.y.numericValue)}))};});
  expect(await data()).toEqual({categories:['East','West'],series:[{name:'Sum of Sales',values:[30,5]}]});
  expect(await view.evaluate(`(() => {const object=document.querySelector('${root}'),rect=object.getBoundingClientRect(),grid=document.querySelector('${ui.grid}').getBoundingClientRect();return {
    bars:object.querySelectorAll('[data-testid^="chart-bar-${object.id}-"]').length,fields:document.querySelector('${fields}').querySelectorAll('button').length,
    pointerEvents:getComputedStyle(object).pointerEvents,visible:rect.right>grid.left && rect.left<grid.right,
    editor:document.querySelector('[data-testid="workbook-chart-editor-panel"]').textContent.includes('PivotChart')};})()`)).toEqual({bars:2,fields:2,pointerEvents:'auto',visible:true,editor:true});
  await view.click(`${fields} [data-field-area="axis"]`); await ui.wait(`!!document.querySelector('[data-testid="workbook-pivot-panel"]') && !document.querySelector('[data-testid="workbook-chart-editor-panel"]')`);
  await ui.select(`[data-testid="workbook-pivot-field-${product}"] select`,'columns');
  const reshaped=await ui.document();
  expect(await data()).toEqual({categories:['East','West'],series:[{name:'Apples',values:[10,5]},{name:'Pears',values:[20,null]}]});
  expect(await view.evaluate(`document.querySelector('${fields} [data-field-area="legend"]').textContent.includes('Product')`)).toBe(true);
  await ui.history(created,reshaped); await ui.reload();
  // Keep native clicks and the strict panel assertion; capture evidence if the
  // intermittent post-reload failure recurs instead of retrying the interaction.
  await view.evaluate(`(() => {
    const names = ['pointerdown','pointerup','click','focusin','gotpointercapture','lostpointercapture'];
    const target = element => element instanceof Element ? {tag:element.tagName, testId:element.getAttribute('data-testid'), label:element.getAttribute('aria-label')} : null;
    const state = () => ({
      buttonRect:document.querySelector('${fields} [data-field-area="axis"]')?.getBoundingClientRect().toJSON(),
      selected:document.querySelector('${root}')?.getAttribute('data-selected'),
      editor:!!document.querySelector('[data-testid="workbook-chart-editor-panel"]'),
      pivot:!!document.querySelector('[data-testid="workbook-pivot-panel"]'),
      focus:target(document.activeElement),
      alerts:Array.from(document.querySelectorAll('[role="alert"]')).map(element=>element.textContent)
    });
    const events = [];
    const listener = event => {
      events.push({name:event.type, target:target(event.target), x:event.clientX, y:event.clientY, ...state()});
      if (events.length > 40) events.shift();
    };
    for (const name of names) document.addEventListener(name, listener, true);
    window.__pivotChartDiagnostic = {read:() => ({events, final:state()}),
      dispose:() => {for (const name of names) document.removeEventListener(name, listener, true);}};
  })()`);
  try {
    await view.click(root); await ui.wait(`!!document.querySelector('[data-testid="workbook-chart-editor-panel"]')`);
    await view.click(`${fields} [data-field-area="axis"]`); await ui.wait(`!!document.querySelector('[data-testid="workbook-pivot-panel"]') && !document.querySelector('[data-testid="workbook-chart-editor-panel"]')`);
    expect(await view.evaluate(`document.querySelector('${root}').dataset.selected ?? ''`)).toBe('');
  } catch (error) {
    const diagnostic = await view.evaluate('window.__pivotChartDiagnostic.read()');
    throw new Error(`PivotChart report opening failed: ${JSON.stringify(diagnostic)}`, {cause:error});
  } finally {
    await view.evaluate('(() => {window.__pivotChartDiagnostic.dispose(); delete window.__pivotChartDiagnostic;})()');
  }
}

export async function exercisePivotResultConsumers(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view,origin);
  await ui.paste('Region\tSales\nNorth\t10\nSouth\t20'); await ui.goTo('A1:B3'); await ui.create();
  const report = Object.values((await ui.document()).pivotTables)[0]!;
  await ui.goTo('A1:B4');
  await ui.input('[data-testid="active-cell-label"]','PivotReport'); await ui.key('Enter'); await ui.saved();
  const named = Object.values((await ui.document()).namedRanges).find(name=>name.name==='PivotReport')!;
  expect(named.source).toEqual({kind:'pivotTableResult',pivotTableId:report.id});
  await ui.button('Insert chart'); await ui.saved();
  const chart = Object.values((await ui.document()).sheetObjects).find(object=>object.kind==='chart')!;
  const source = {kind:'pivotTableResult',pivotTableId:report.id,orientation:'columns'};
  expect(chart.chart?.source).toEqual(source); expect(chart.chart?.pivotChart ?? false).toBe(false);
  const kind = '[data-testid="chart-editor-source-kind-select"]';
  expect(await view.evaluate(`document.querySelector('${kind}').value`)).toBe('pivotTableResult');
  await ui.select(kind,'range'); expect((await ui.document()).sheetObjects[chart.id].chart?.source?.kind).toBe('range');
  await ui.select(kind,'pivotTableResult'); expect((await ui.document()).sheetObjects[chart.id].chart?.source).toEqual(source);
  await ui.wait(`document.querySelector('[data-testid="chart-bar-${chart.id}-0-2"]')?.getAttribute('data-value') === '30'`);
  const before = await ui.document();
  await ui.goTo('A1'); await ui.wait(`!!document.querySelector('[data-testid="workbook-pivot-panel"]')`);
  await view.click('[data-testid="workbook-pivot-presentation"]'); await ui.select('[data-testid="workbook-pivot-grand-totals"]','off');
  const after = await ui.document();
  expect(Object.values(after.namedRanges).find(name=>name.name==='PivotReport')).toMatchObject({end:{row:2,col:1},source:{kind:'pivotTableResult',pivotTableId:report.id}});
  expect(after.sheetObjects[chart.id].chart?.source).toEqual(source);
  expect(await ui.read(snapshot=>snapshot.chartData(chart.id)?.categories.map(category=>category.text))).toEqual(['North','South']);
  await ui.wait(`!document.querySelector('[data-testid="chart-bar-${chart.id}-0-2"]')`);
  await ui.history(before,after); await ui.reload();
}

export async function exercisePivotAcceptance(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view,origin); await ui.settings({'Date order':'ymd'});
  await ui.paste('Date\tRegion\tProduct\tUnits\tSales\tRaw Date\n=F2\tEast\tA\t2\t20\t2026-01-01\n=F3\tEast\tB\t4\t40\t2026-01-02\n=F4\tWest\tA\t6\t60\t2026-01-03\n=F5\tWest\tB\t8\t80\t2026-01-04');
  await ui.goTo('A2:A5'); await view.click('[data-testid="workbook-number-format"]'); await view.evaluate(`document.querySelector('[role="menu"][aria-label="Number format options"] [role="menuitem"]').scrollIntoView({block: 'nearest'})`); await view.click('[role="menu"][aria-label="Number format options"] [role="menuitem"]');
  await ui.input('[data-testid="workbook-number-format-pattern"]','yyyy-mm-dd'); await ui.button('Apply','[data-testid="workbook-custom-number-format"]'); await ui.saved();
  await ui.goTo('A1:E5'); await ui.create();
  const initial = await ui.document(), report = Object.values(initial.pivotTables)[0]!, sourceSheetId = initial.sheetOrder[0];
  const [date,region,product] = report.definition.rowFieldIds, [units,sales] = report.definition.measures;
  const result = () => ui.document().then(document=>document.results.pivots[report.id]!);
  expect((await result()).fields.map(field=>({name:field.name,kind:field.kind}))).toEqual([
    {name:'Date',kind:'date'},{name:'Region',kind:'text'},{name:'Product',kind:'text'},{name:'Units',kind:'number'},{name:'Sales',kind:'number'}]);
  expect(await ui.read(snapshot=>{const cell=snapshot.cell(sourceSheetId,{row:1,col:0});return {input:cell?.input,source:cell?.source?.kind};})).toEqual({input:'=F2',source:'formula'});
  expect((await result()).layout.cells.find(cell=>cell.fieldId===date && cell.role==='rowMember')).toMatchObject({source:{kind:'temporal',temporalKind:'date'},displayFormat:'yyyy-mm-dd'});
  expect(report.definition.measures.map(measure=>measure.caption)).toEqual(['Sum of Units','Sum of Sales']);
  await ui.button('Remove Sum of Units',`[data-testid="workbook-pivot-item-${units.id}"]`);
  await ui.select(`[data-testid="workbook-pivot-field-${units.sourceFieldId}"] select`,'values');
  const afterAdd = (await ui.document()).pivotTables[report.id].definition;
  expect(afterAdd.measures.map(measure=>measure.caption)).toEqual(['Sum of Sales','Sum of Units']);
  const measureRoot = `[data-testid="workbook-pivot-measure-${sales.id}"]`;
  await view.evaluate(`document.querySelector('${measureRoot} summary').scrollIntoView({block:'center'})`); await view.click(`${measureRoot} summary`);
  await ui.select(`${measureRoot} > label select`,'average');
  await dragPivotField(view,ui,`pivot-drag-item-${product}`,'columns');
  await dragPivotField(view,ui,`pivot-drag-item-${date}`,'filters');
  const reshaped = (await ui.document()).pivotTables[report.id].definition;
  expect(reshaped).toMatchObject({rowFieldIds:[region],columnFieldIds:[product],filters:[{fieldId:date,kind:"items"}]});
  expect(reshaped.measures.map(measure=>({caption:measure.caption,summarizeBy:measure.summarizeBy}))).toEqual([{caption:'Average of Sales',summarizeBy:'average'},{caption:'Sum of Units',summarizeBy:'sum'}]);
  await view.click('[data-testid^="pivot-table-filter-anchor-"]');
  expect(await view.evaluate(`Array.from(document.querySelectorAll('[data-testid^="pivot-table-filter-member-"]')).map(label=>label.textContent.trim())`)).toEqual(['2026-01-01','2026-01-02','2026-01-03','2026-01-04']);
  await view.click('[data-testid="pivot-table-filter-member-2"] input'); await view.click('[data-testid="pivot-table-filter-member-3"] input');
  await view.click('[data-testid="pivot-table-filter-apply"]'); await ui.saved();
  expect((await ui.document()).pivotTables[report.id].definition.filters[0]).toMatchObject({kind:'items',fieldId:date,mode:'include'});
  expect((await ui.document()).pivotTables[report.id].definition.filters[0].items).toHaveLength(2);
  const values = async () => (await result()).result.cells.filter(cell=>cell.role==='value' && cell.coordinates.measureId===sales.id).map(cell=>plain(cell.value)).sort((a,b)=>Number(a)-Number(b));
  expect(await values()).toEqual([20,40]);
  await ui.button('Sheet1','[role="tablist"]'); await ui.goTo('E2'); await ui.paste('100');
  await ui.button('Pivot 1','[role="tablist"]'); await ui.goTo('A1'); expect(await values()).toEqual([20,40]);
  await ui.button('Refresh','[data-testid="workbook-pivot-panel"]'); await ui.saved(); expect(await values()).toEqual([40,100]);
  const referenceGenerated = async () => {
    const cell = (await result()).layout.cells.find(cell=>cell.role==='value' && cell.measureId===sales.id && plain(cell.value)===100)!;
    const address = String.fromCharCode(65+report.anchor.col+cell.offset.col)+(report.anchor.row+cell.offset.row+1);
    const input = `='Pivot 1'!${address}`;
    await ui.button('Sheet1','[role="tablist"]'); await ui.goTo('G1'); await ui.paste(input);
    expect(await ui.read(snapshot=>({input:snapshot.cell(sourceSheetId,{row:0,col:6})?.input,value:plain(snapshot.cell(sourceSheetId,{row:0,col:6})?.value)}))).toEqual({input,value:100});
    await ui.button('Pivot 1','[role="tablist"]'); await ui.goTo('A1'); return input;
  };
  await referenceGenerated(); const beforeDrag = await ui.document();
  await dragPivotField(view,ui,`pivot-drag-item-${product}`,'rows',false,'end');
  const afterDrag = await ui.document(); expect(afterDrag.pivotTables[report.id].definition).toMatchObject({rowFieldIds:[region,product],columnFieldIds:[]});
  await ui.history(beforeDrag,afterDrag); const input = await referenceGenerated();
  await ui.reload(); const final = await ui.document();
  expect(Object.keys(final.pivotTables)).toHaveLength(1); expect(Object.keys(final.pivotSources)).toHaveLength(1);
  expect(final.pivotTables[report.id].definition).toMatchObject({rowFieldIds:[region,product],columnFieldIds:[],filters:[{fieldId:date,kind:"items"}]});
  expect(final.pivotTables[report.id].definition.filters[0].items).toHaveLength(2);
  expect(final.pivotTables[report.id].definition.measures.map(measure=>({sourceFieldId:measure.sourceFieldId,summarizeBy:measure.summarizeBy}))).toEqual([{sourceFieldId:sales.sourceFieldId,summarizeBy:'average'},{sourceFieldId:units.sourceFieldId,summarizeBy:'sum'}]);
  expect((await result()).fields.find(field=>field.id===date)?.kind).toBe('date');
  expect((await result()).layout.cells.find(cell=>cell.role==='grandTotalLabel')?.value).toBe('Grand Total');
  expect(await ui.read(snapshot=>({formula:snapshot.cell(sourceSheetId,{row:0,col:6})?.input,value:plain(snapshot.cell(sourceSheetId,{row:0,col:6})?.value),date:snapshot.cell(sourceSheetId,{row:1,col:0})?.input,dateSource:snapshot.cell(sourceSheetId,{row:1,col:0})?.source?.kind}))).toEqual({formula:input,value:100,date:'=F2',dateSource:'formula'});
}

export const pivotIntegrationScenarios = [
  ["completes the PivotTable M2 acceptance scenario across reload", exercisePivotAcceptance],
  ["keeps named ranges and charts bound to the latest PivotTable result", exercisePivotResultConsumers],
  ["renders a synchronized PivotChart without report totals", exerciseSynchronizedPivotChart],
  ["renders and operates a floating Pivot slicer", exerciseFloatingPivotSlicer],
  ["renders and operates a floating Pivot timeline", exerciseFloatingPivotTimeline],
  ["generates GETPIVOTDATA when a formula points at a PivotTable value", exercisePivotFormulaReference],
] as const;
