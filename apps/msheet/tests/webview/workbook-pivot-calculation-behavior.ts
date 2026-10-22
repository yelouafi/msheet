import {expect} from "bun:test";
import {cellMenu} from "./workbook-context-menu-behavior";
import {openPivotBrowser, plainPivotValue as plain} from "./workbook-pivot-browser";
type Browser = Awaited<ReturnType<typeof openPivotBrowser>>;
async function observePivotWorker(view:Bun.WebView) {
  await view.evaluate(`(()=>{const post=Worker.prototype.postMessage;window.__pivotCalculationRequests=0;
    Worker.prototype.postMessage=function(...args){if(args[0]?.request?.numericBackendId==='number')window.__pivotCalculationRequests++;return post.apply(this,args);};})()`);
}
async function reveal(view:Bun.WebView,selector:string) {
  await view.evaluate(`document.querySelector(${JSON.stringify(selector)}).scrollIntoView({block:'center'})`);await view.click(selector);
}
async function calculation(view:Bun.WebView,ui:Browser,root:string,kind:string) {
  await ui.select(`${root} > div:nth-child(1) select`,kind);
  await ui.wait(`document.querySelector('${root} > div:nth-child(1) select')?.value`,kind);
  await ui.wait(`!document.querySelector('[data-testid="workbook-pivot-panel"] fieldset').disabled`);await ui.saved();
}
export async function exercisePivotBaseFieldCalculations(view:Bun.WebView,origin:string) {
  const ui=await openPivotBrowser(view,origin);await observePivotWorker(view);
  await ui.paste('Region\tSales\nEast\t20\nWest\t30\nNorth\t10');await ui.goTo('A1:B4');await ui.create();
  await ui.select('select[aria-label="Add to… Sales"]','values');
  const initial=await ui.document(),report=Object.values(initial.pivotTables)[0]!,measure=report.definition.measures[1]!,field=report.definition.rowFieldIds[0]!;
  const captionInput=`[data-testid="workbook-pivot-measure-${measure.id}"] input[type="text"]`,root=`[data-testid="workbook-pivot-calculation-${measure.id}"]`;
  await ui.valueSettings(measure.id);await ui.wait(`!!document.querySelector('${root}')`);
  await ui.commit(captionInput,report.definition.measures[0]!.caption);
  await ui.wait(`document.querySelector('[data-testid="workbook-pivot-panel"] [role="alert"]')?.textContent`,'Use a unique value-field name.');
  expect(await ui.document()).toEqual(initial);
  expect(await view.evaluate(`document.querySelector('${captionInput}').value`)).toBe(report.definition.measures[0]!.caption);
  // Escape reverts the rejected draft before the next caption is typed.
  await view.evaluate(`document.querySelector('${captionInput}').dispatchEvent(new KeyboardEvent('keydown', {key: 'Escape', bubbles: true, cancelable: true}))`);
  const modes=[
    ['differenceFrom','Difference From Previous',[null,10,-20,null]],
    ['percentDifferenceFrom','% Difference From Previous',[null,0.5,-0.666667,null]],
    ['runningTotal','Running Total',[20,50,60,60]],
    ['percentRunningTotal','% Running Total',[0.333333,0.833333,1,1]],
    ['rankSmallestToLargest','Rank Smallest to Largest',[2,3,1,null]],
    ['rankLargestToSmallest','Rank Largest to Smallest',[2,1,3,null]],
  ] as const;
  for(const [kind,caption,expected] of modes) {
    await ui.commit(captionInput,caption);await ui.saved();
    const before=await ui.document();await calculation(view,ui,root,kind);
    const after=await ui.document(),next=after.pivotTables[report.id]!.definition.measures[1]!;
    expect(next).toMatchObject({id:measure.id,sourceFieldId:measure.sourceFieldId,caption,summarizeBy:'sum',valueCalculation:{kind,baseFieldId:field}});
    expect(after.pivotTables[report.id]!.definition.measures[0]).toEqual(report.definition.measures[0]);
    const cells=after.results.pivots[report.id]!.result.cells.filter(cell=>cell.coordinates.measureId===measure.id&&cell.coordinates.column.length===0);
    expect(cells.map(cell=>cell.coordinates.row.map(member=>member.value).join('/')||'Grand Total')).toEqual(['East','West','North','Grand Total']);
    expect(cells.map(cell=>{const value=plain(cell.value);return typeof value==='number'?Math.round(value*1e6)/1e6:value;})).toEqual(expected);
    const percent=kind.startsWith('percent');
    expect(after.results.pivots[report.id]!.result.measures[1]!.displayFormat).toBe(percent?'0.00%':undefined);
    expect(Number(await view.evaluate('window.__pivotCalculationRequests'))).toBeGreaterThan(0);
    await ui.history(before,after);
    await ui.valueSettings(measure.id);await ui.wait(`!!document.querySelector('${root}')`);
    expect(await view.evaluate(`document.querySelector('${root} > div:nth-child(1) select').value`)).toBe(kind);
    expect(await view.evaluate(`document.querySelector('${root} > div:nth-child(2) select').selectedOptions[0].textContent.trim()`)).toBe('Region');
    const needsItem=kind==='differenceFrom'||kind==='percentDifferenceFrom';
    expect(await view.evaluate(`!!document.querySelector('${root} > div:nth-child(3) select')`)).toBe(needsItem);
    if(needsItem) {
      expect(next.valueCalculation).toMatchObject({baseItem:{kind:'previous'}});
      expect(await view.evaluate(`Array.from(document.querySelector('${root} > div:nth-child(3) select').options).map(option=>option.textContent.trim())`))
        .toEqual(['(previous)','(next)','East','West','North']);
      expect(await view.evaluate(`document.querySelector('${root} > div:nth-child(3) select').value`)).toBe('previous');
    }
  }
  await ui.reload();
}
export async function exercisePivotAutomaticSubtotals(view:Bun.WebView,origin:string) {
  const ui=await openPivotBrowser(view,origin);await observePivotWorker(view);
  await ui.paste('Region\tCity\tSales\nEast\tBoston\t20\nWest\tMiami\t30');await ui.goTo('A1:C3');await ui.create();
  const before=await ui.document(),report=Object.values(before.pivotTables)[0]!,field=report.definition.rowFieldIds[0]!;
  const root=`[data-testid="workbook-pivot-axis-presentation-${field}"]`,select=`${root} > div > div:nth-child(2) select`;
  await ui.section(root);await ui.select(select,'automatic');
  await ui.wait(`document.querySelector('${select}')?.value`,'automatic');
  await ui.wait(`!document.querySelector('[data-testid="workbook-pivot-panel"] fieldset').disabled`);await ui.saved();
  const after=await ui.document();
  expect(after.pivotTables[report.id]!.definition.subtotals).toEqual([{fieldId:field,mode:'automatic'}]);
  expect(await ui.read(snapshot=>({end:snapshot.pivotReports()[0]!.range!.end,
    label:plain(snapshot.cell(report.sheetId,{row:2,col:0})?.value),value:plain(snapshot.cell(report.sheetId,{row:2,col:2})?.value)})))
    .toEqual({end:{row:5,col:2},label:'East Total',value:20});
  expect(Number(await view.evaluate('window.__pivotCalculationRequests'))).toBeGreaterThan(0);
  await ui.history(before,after);await ui.reload();
  await ui.section(root);await ui.wait(`document.querySelector('${select}')?.value`,'automatic');
}
export async function exercisePivotDateGrouping(view:Bun.WebView,origin:string) {
  const ui=await openPivotBrowser(view,origin);await observePivotWorker(view);
  await ui.paste('Date\tSales\n2024-01-05\t10\n2024-03-15\t20\n2025-01-10\t30\n2025-04-02\t40');await ui.goTo('A1:B5');await ui.create();
  const before=await ui.document(),report=Object.values(before.pivotTables)[0]!,field=report.definition.rowFieldIds[0]!;
  const select=`[data-testid="workbook-pivot-date-grouping-${field}"]`;
  await ui.select(select,'yearsQuartersMonths');await ui.wait(`document.querySelector('${select}')?.value`,'yearsQuartersMonths');
  await ui.wait(`!document.querySelector('[data-testid="workbook-pivot-panel"] fieldset').disabled`);await ui.saved();
  const after=await ui.document();
  expect(after.pivotTables[report.id]!.definition.dateGroupings).toEqual([{fieldId:field,levels:['year','quarter','month']}]);
  expect(after.results.pivots[report.id]!.result.rowTree.map(year=>({value:year.value,quarters:year.children.map(quarter=>quarter.value)})))
    .toEqual([{value:'2024',quarters:['Q1']},{value:'2025',quarters:['Q1','Q2']}]);
  expect(await ui.read(snapshot=>[0,1,2].map(col=>plain(snapshot.cell(report.sheetId,{row:0,col})?.value))))
    .toEqual(['Years','Quarters','Months']);
  expect(Number(await view.evaluate('window.__pivotCalculationRequests'))).toBeGreaterThan(0);
  await ui.history(before,after);await ui.reload();await ui.wait(`document.querySelector('${select}')?.value`,'yearsQuartersMonths');
}
export async function exercisePivotNumericGrouping(view:Bun.WebView,origin:string) {
  const ui=await openPivotBrowser(view,origin);await observePivotWorker(view);
  await ui.paste('Amount\tSales\n-5\t10\n0\t20\n9.5\t30\n10\t40\n19.99\t50\n20\t60\n30\t70\n35\t80');await ui.goTo('A1:B9');await ui.create();
  await ui.select('select[aria-label="Add to… Amount"]','rows');
  const before=await ui.document(),report=Object.values(before.pivotTables)[0]!,field=report.definition.rowFieldIds[0]!;
  const root=`[data-testid="workbook-pivot-numeric-grouping-${field}"]`;
  await ui.section(root);
  await ui.wait(`document.querySelector('${root} input')?.value`,'-5');
  const inputs=()=>view.evaluate(`Array.from(document.querySelectorAll('${root} input')).map(input=>input.value)`);
  expect(await inputs()).toEqual(['-5','35','5']);
  expect(await view.evaluate(`document.activeElement===document.querySelector('${root} input')`)).toBe(true);
  await ui.input(`${root} form > div:nth-child(3) input`,'0');
  await ui.button('Apply',root);
  await ui.wait(`document.querySelector('[data-testid="workbook-pivot-panel"] [role="alert"]')?.textContent?.includes('By greater than zero')`);
  expect(await ui.document()).toEqual(before);
  expect(await inputs()).toEqual(['-5','35','0']);
  for(const [index,value] of ['0','30','10'].entries())await ui.input(`${root} form > div:nth-child(${index+1}) input`,value);
  await ui.button('Apply',root);await ui.wait(`!document.querySelector('[data-testid="workbook-pivot-panel"] fieldset').disabled`);await ui.saved();
  const after=await ui.document();
  expect(after.pivotTables[report.id]!.definition.numericGroupings).toEqual([{fieldId:field,start:{kind:'number',value:0},end:{kind:'number',value:30},step:{kind:'number',value:10}}]);
  expect(after.results.pivots[report.id]!.result.rowTree.map(member=>member.value)).toEqual(['<0','0–<10','10–<20','20–30','>30']);
  expect(after.results.pivots[report.id]!.fields.find(item=>item.id===`${field}:numeric-group`)).toEqual({id:`${field}:numeric-group`,kind:'text',name:'Amount Groups',sourceColumn:0,
    numericGrouping:{sourceFieldId:field,start:{kind:'number',value:0},end:{kind:'number',value:30},step:{kind:'number',value:10}}});
  expect(await ui.read(snapshot=>plain(snapshot.cell(report.sheetId,{row:0,col:0})?.value))).toBe('Amount Groups');
  expect(await view.evaluate(`document.querySelector('${root} > [data-panel-section-toggle] span span').textContent`)).toBe('0 to 30 by 10');
  expect(await inputs()).toEqual(['0','30','10']);
  expect(Number(await view.evaluate('window.__pivotCalculationRequests'))).toBeGreaterThan(0);
  await ui.history(before,after);await ui.reload();await ui.section(root);
  expect(await inputs()).toEqual(['0','30','10']);
  await ui.button('Clear grouping',root);await ui.wait(`!document.querySelector('[data-testid="workbook-pivot-panel"] fieldset').disabled`);await ui.saved();
  const cleared=await ui.document();
  expect(cleared.pivotTables[report.id]!.definition.numericGroupings).toEqual([]);
  expect(await inputs()).toEqual(['-5','35','5']);
  await ui.history(after,cleared);await ui.reload();
}
export async function exercisePivotSelectedGrouping(view:Bun.WebView,origin:string) {
  const ui=await openPivotBrowser(view,origin);await observePivotWorker(view);
  await ui.paste('Region\tSales\nEast\t10\nNorth\t20\nSouth\t30\nWest\t40');await ui.goTo('A1:B5');await ui.create();
  const before=await ui.document(),report=Object.values(before.pivotTables)[0]!,field=report.definition.rowFieldIds[0]!;
  const workerRequests=Number(await view.evaluate('window.__pivotCalculationRequests'));
  await ui.goTo('A2:A3');await cellMenu(view,1,0);
  await ui.wait(`!!document.querySelector('[data-testid="workbook-context-pivot.group"]')`);
  await reveal(view,'[data-testid="workbook-context-pivot.group"]');await ui.wait(`!document.querySelector('[data-testid="workbook-context-menu"]')`);await ui.saved();
  const grouped=await ui.document(),rule=grouped.pivotTables[report.id]!.definition.manualGroupings[0]!;
  expect(rule).toEqual({fieldId:field,fieldName:'Region Groups',groups:[{id:`${field}:manual-group:1`,name:'Group1',items:['East','North']}]});
  expect(grouped.results.pivots[report.id]!.result.rowTree.map(member=>member.displayValue)).toEqual(['Group1','South','West']);
  expect(await ui.read(snapshot=>plain(snapshot.cell(report.sheetId,{row:1,col:1})?.value))).toBe(30);
  expect(Number(await view.evaluate('window.__pivotCalculationRequests'))).toBeGreaterThan(workerRequests);
  const memberId=grouped.results.pivots[report.id]!.result.rowTree[0]!.id;
  await ui.history(before,grouped);
  const root=`[data-testid="workbook-pivot-manual-grouping-${field}"]`;
  await ui.section(root);await ui.input(`${root} form:first-of-type > div:nth-child(1) input`,'Territories');
  await ui.input(`${root} form:first-of-type > div:nth-child(2) input`,'Atlantic');await ui.button('Apply',`${root} form:first-of-type`);await ui.saved();
  const renamed=await ui.document();expect(renamed.pivotTables[report.id]!.definition.manualGroupings[0]).toMatchObject({fieldName:'Territories',groups:[{id:rule.groups[0]!.id,name:'Atlantic'}]});
  expect(renamed.results.pivots[report.id]!.result.rowTree[0]).toMatchObject({id:memberId,displayValue:'Atlantic'});
  expect(await ui.read(snapshot=>plain(snapshot.cell(report.sheetId,{row:0,col:0})?.value))).toBe('Territories');
  await ui.history(grouped,renamed);await ui.reload();
  await ui.goTo('A2');await cellMenu(view,1,0);await ui.wait(`!!document.querySelector('[data-testid="workbook-context-pivot.ungroup"]')`);
  await reveal(view,'[data-testid="workbook-context-pivot.ungroup"]');await ui.wait(`!document.querySelector('[data-testid="workbook-context-menu"]')`);await ui.saved();
  const cleared=await ui.document();expect(cleared.pivotTables[report.id]!.definition.manualGroupings).toEqual([]);
  expect(cleared.results.pivots[report.id]!.result.rowTree.map(member=>member.displayValue)).toEqual(['East','North','South','West']);
  await ui.history(renamed,cleared);await ui.reload();
}
export const pivotCalculationScenarios = [
  ['calculates PivotTable base-field modes in a worker and exposes shared controls',exercisePivotBaseFieldCalculations],
  ['shows automatic PivotTable field subtotals in a real browser',exercisePivotAutomaticSubtotals],
  ['groups PivotTable dates from the field panel in a real browser',exercisePivotDateGrouping],
  ['groups PivotTable numbers through the worker in a real browser',exercisePivotNumericGrouping],
  ['manually groups selected PivotTable items from the grid menu in a real browser',exercisePivotSelectedGrouping],
] as const;
