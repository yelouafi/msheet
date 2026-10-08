import {cellMenu} from "./workbook-context-menu-behavior";
import {expect} from "bun:test";
import {openPivotBrowser, plainPivotValue as plain} from "./workbook-pivot-browser";
const simple = "Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30";
const nested = "Region\tCity\tSales\nEast\tBoston\t20\nEast\tCambridge\t10\nWest\tMiami\t30";
export async function exerciseEmptyPivot(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view, origin); await ui.paste(simple); await ui.goTo("A1:C3");
  const before = await ui.document(); await ui.create(false);
  const after = await ui.document(), report = Object.values(after.pivotTables)[0]!;
  expect(report.definition).toMatchObject({rowFieldIds: [], columnFieldIds: [], filters: [], measures: []});
  expect(await view.evaluate(`Array.from(document.querySelectorAll('[data-testid^="workbook-pivot-area-"]')).map(area => area.querySelectorAll('[data-testid^="workbook-pivot-item-"]').length).join(',')`)).toBe("0,0,0,0");
  expect(await ui.read(snapshot => snapshot.pivotReports()[0]!.range)).toEqual({start: {row: 0, col: 0}, end: {row: 0, col: 0}});
  await ui.history(before, after); await ui.reload();
}
export async function exercisePivotSheetGrowth(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view, origin); await ui.paste(simple);
  await ui.button("Add sheet"); await ui.button("Sheet1", '[role="tablist"]'); await ui.goTo("A1:C3");
  const before = await ui.document();
  await ui.button("Create PivotTable");
  await ui.wait(`!!document.querySelector('[role="dialog"]')`);
  await ui.select('[role="dialog"] select', 'existingSheet');
  await ui.input('[role="dialog"] input:not([type="checkbox"])', '');
  await ui.button('Create', '[role="dialog"]');
  await ui.wait(`document.querySelector('[role="dialog"] [role="alert"]')?.textContent`, 'Choose a worksheet and enter a valid cell, like E1.');
  expect(await ui.document()).toEqual(before);
  await ui.input('[role="dialog"] input:not([type="checkbox"])', 'Z100');
  await view.click('[role="dialog"] input[type="checkbox"]');
  await ui.button('Create', '[role="dialog"]');
  await ui.wait(`!!document.querySelector('[data-testid="workbook-pivot-panel"]') && !document.querySelector('[role="dialog"]')`);
  await ui.saved();
  const after = await ui.document();
  expect(await ui.read(snapshot => {
    const report = snapshot.pivotReports()[0]!, target = snapshot.sheet(report.sheetId), sibling = snapshot.sheet("sheet-2");
    return {grewRows: target.rows === report.range!.end.row + 1 && target.rows > 100,
      grewCols: target.columns === report.range!.end.col + 1 && target.columns > 26, sibling: {rows: sibling.rows, cols: sibling.columns}};
  })).toEqual({grewRows: true, grewCols: true, sibling: {rows: 100, cols: 26}});
  const range = await ui.read(snapshot => snapshot.pivotReports()[0]!.range!);
  // Navigating to the final generated cell verifies the grid accepts the new extent.
  const column = (n: number) => {let s = ''; for (n++; n; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s;};
  await ui.goTo(`${column(range.end.col)}${range.end.row + 1}`);
  await ui.history(before, after); await ui.reload();
}
async function memberButton(view: Bun.WebView, label: string) {
  return view.evaluate(`(() => {const button = document.querySelector('[aria-label="${label}"]');
    const rect = button.getBoundingClientRect(); return {expanded: button.getAttribute('aria-expanded'), axis: button.getAttribute('data-member-axis'),
      width: Math.round(rect.width), height: Math.round(rect.height), radius: getComputedStyle(button).borderTopLeftRadius,
      strokes: button.querySelector('[data-testid="pivot-table-member-expansion-icon"]')?.childElementCount,
      reachable: document.elementFromPoint(rect.left + rect.width/2, rect.top + rect.height/2)?.closest('button') === button};})()`);
}
export async function exercisePivotRowMembers(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view, origin); await ui.paste(nested); await ui.goTo("A1:C4"); await ui.create();
  await ui.wait(`!!document.querySelector('[aria-label="Collapse East"]')`);
  const before = await ui.document(); await view.click('[aria-label="Collapse East"]');
  await ui.wait(`!!document.querySelector('[aria-label="Expand East"]')`);
  const collapsed = await ui.document(), report = Object.values(collapsed.pivotTables)[0]!, state = collapsed.results.pivots[report.id]!;
  expect(report.definition.collapsedRowMemberIds).toEqual([state.result.rowTree[0]!.id]);
  expect(await ui.read(snapshot => ({end: snapshot.pivotReports()[0]!.range!.end,
    cells: [[1,0],[1,1],[1,2],[2,0]].map(([row,col]) => plain(snapshot.cell(report.sheetId, {row: row!, col: col!})?.value))})))
    .toEqual({end: {row: 3, col: 2}, cells: ["East", null, 30, "West"]});
  expect(plain(state.result.cells.find(cell => cell.coordinates.row.at(-1)?.value === "Cambridge" && cell.coordinates.column.length === 0)?.value)).toBe(10);
  expect(await memberButton(view, "Expand East")).toMatchObject({expanded: "false", width: 16, height: 16, radius: "0px", strokes: 2, reachable: true});
  await ui.history(before, collapsed); await ui.reload();
  await view.click('[aria-label="Expand East"]'); await ui.wait(`!!document.querySelector('[aria-label="Collapse East"]')`);
  expect((await ui.document()).pivotTables[report.id]!.definition.collapsedRowMemberIds ?? []).toEqual([]);
  expect(await ui.read(snapshot => ({end: snapshot.pivotReports()[0]!.range!.end, child: plain(snapshot.cell(report.sheetId, {row: 2, col: 1})?.value)})))
    .toEqual({end: {row: 4, col: 2}, child: "Cambridge"});
  await ui.reload();
}
export async function exercisePivotColumnMembers(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view, origin); await ui.paste("Region\tYear\tQuarter\tSales\nEast\tFY25\tQ1\t20\nEast\tFY25\tQ2\t10\nWest\tFY25\tQ1\t5\nWest\tFY26\tQ1\t7");
  await ui.goTo("A1:D5"); await ui.create(); await ui.move("Year", "columns"); await ui.move("Quarter", "columns");
  await ui.wait(`!!document.querySelector('[aria-label="Collapse FY25"]')`);
  const before = await ui.document(); await view.click('[aria-label="Collapse FY25"]'); await ui.wait(`!!document.querySelector('[aria-label="Expand FY25"]')`);
  const collapsed = await ui.document(), report = Object.values(collapsed.pivotTables)[0]!, state = collapsed.results.pivots[report.id]!;
  expect(report.definition.collapsedColumnMemberIds).toEqual([state.result.columnTree[0]!.id]);
  expect(await ui.read(snapshot => ({end: snapshot.pivotReports()[0]!.range!.end,
    cells: [[0,1],[1,1],[3,1],[4,1]].map(([row,col]) => plain(snapshot.cell(report.sheetId, {row: row!, col: col!})?.value))})))
    .toEqual({end: {row: 5, col: 3}, cells: ["FY25", null, 30, 5]});
  expect(plain(state.result.cells.find(cell => cell.coordinates.row.some(member => member.value === "East") && cell.coordinates.column.at(-1)?.value === "Q2")?.value)).toBe(10);
  expect(await memberButton(view, "Expand FY25")).toMatchObject({expanded: "false", axis: "column", width: 16, height: 16, radius: "0px", strokes: 2, reachable: true});
  await ui.history(before, collapsed); await ui.reload();
  await view.click('[aria-label="Expand FY25"]'); await ui.wait(`!!document.querySelector('[aria-label="Collapse FY25"]')`);
  expect((await ui.document()).pivotTables[report.id]!.definition.collapsedColumnMemberIds ?? []).toEqual([]);
  expect(await ui.read(snapshot => ({end: snapshot.pivotReports()[0]!.range!.end, child: plain(snapshot.cell(report.sheetId, {row: 1, col: 1})?.value)})))
    .toEqual({end: {row: 5, col: 4}, child: "Q1"});
  await ui.reload();
}
type PivotBrowser = Awaited<ReturnType<typeof openPivotBrowser>>;
const presentation = '[data-testid="workbook-pivot-presentation"]';
async function layout(view: Bun.WebView, ui: PivotBrowser, mode: string) {
  if (!await view.evaluate(`document.querySelector('${presentation}')?.open`)) await view.click(`${presentation} summary`);
  await ui.select('[data-testid="workbook-pivot-report-layout"]', mode);
  expect(Object.values((await ui.document()).pivotTables)[0]!.definition.reportLayout).toBe(mode);
}
async function nestedPivot(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view, origin); await ui.paste(nested); await ui.goTo("A1:C4"); await ui.create(); return ui;
}
export async function exercisePivotLayouts(view: Bun.WebView, origin: string) {
  const ui = await nestedPivot(view, origin), before = await ui.document();
  await layout(view, ui, "compact");
  expect(await ui.read(snapshot => {
    const report = snapshot.pivotReports()[0]!, cell = (row: number, col: number) => snapshot.cell(report.sheetId, {row,col});
    return {end: report.range!.end, header: plain(cell(0,0)?.value), group: plain(cell(1,0)?.value), child: plain(cell(2,0)?.value),
      indent: cell(2,0)?.format?.indent ?? 0, value: plain(cell(2,1)?.value)};
  })).toEqual({end:{row:6,col:1},header:"Row Labels",group:"East",child:"Boston",indent:3,value:20});
  await ui.history(before, await ui.document());
  await layout(view, ui, "outline");
  expect(await ui.read(snapshot => {
    const report = snapshot.pivotReports()[0]!, cell = (row: number, col: number) => plain(snapshot.cell(report.sheetId,{row,col})?.value);
    return {end: report.range!.end, group: cell(1,0), child: cell(2,1), value: cell(2,2)};
  })).toEqual({end:{row:6,col:2},group:"East",child:"Boston",value:20});
  await layout(view, ui, "tabular");
  expect(await ui.read(snapshot => {const report = snapshot.pivotReports()[0]!; return {end:report.range!.end,
    child:plain(snapshot.cell(report.sheetId,{row:1,col:1})?.value),value:plain(snapshot.cell(report.sheetId,{row:1,col:2})?.value)};}))
    .toEqual({end:{row:4,col:2},child:"Boston",value:20});
  await ui.select(`${presentation} label:nth-of-type(3) select`, "false");
  const doc = await ui.document(), report = Object.values(doc.pivotTables)[0]!;
  expect(report.definition.repeatItemLabels).toBe(false);
  expect(await ui.read(snapshot => [[1,0],[2,0],[2,1],[2,2]].map(([row,col]) => plain(snapshot.cell(report.sheetId,{row:row!,col:col!})?.value))))
    .toEqual(["East",null,"Cambridge",10]);
  expect(doc.results.pivots[report.id]!.result.cells.find(cell => cell.coordinates.row.at(-1)?.value === "Cambridge")?.coordinates.row.map(member => member.value))
    .toEqual(["East","Cambridge"]);
  await ui.reload();
}
export async function exercisePivotConditionalScope(view: Bun.WebView, origin: string) {
  const ui = await nestedPivot(view, origin); await layout(view, ui, "compact"); await ui.goTo("B3");
  await ui.button("Conditional formatting"); await ui.button("New rule");
  await ui.wait(`!!document.querySelector('[data-testid="conditional-format-apply-scope"]')`);
  await ui.select('[data-testid="conditional-format-apply-scope"]', 'pivotTableValues');
  const report = Object.values((await ui.document()).pivotTables)[0]!, measure = report.definition.measures[0]!;
  expect(await view.evaluate(`document.querySelector('input[aria-label="Apply to range"]').disabled`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="conditional-format-apply-scope"]').selectedOptions[0].textContent.trim()`))
    .toBe(`All cells showing ${measure.caption} values in ${report.name}`);
  const before = await ui.document(); await ui.button("Add rule");
  const scope = {kind:"pivotTableValues",pivotTableId:report.id,measureId:measure.id};
  const covered = () => ui.read(snapshot => {
    const rule = snapshot.sheet(report.sheetId).conditionalFormats![0]!;
    return {scope:rule.scope, cells:rule.ranges.flatMap(range => {
      const cells:string[]=[];for(let row=range.start.row;row<=range.end.row;row++)for(let col=range.start.col;col<=range.end.col;col++)cells.push(`${row},${col}`);return cells;
    }).sort()};
  });
  expect(await covered()).toEqual({scope,cells:["2,1","3,1","5,1","6,1"]});
  await ui.history(before, await ui.document());
  await view.click('[role="complementary"][aria-label="Conditional formatting"] button[aria-label="Close inspector"]');
  await ui.goTo("A1"); await ui.wait(`!!document.querySelector('[data-testid="workbook-pivot-panel"]')`);
  await layout(view, ui, "tabular");
  expect(await covered()).toEqual({scope,cells:["1,2","2,2","3,2","4,2"]});
  await ui.reload(); expect(await covered()).toEqual({scope,cells:["1,2","2,2","3,2","4,2"]});
}
export async function exercisePivotRegionSelection(view: Bun.WebView, origin: string) {
  const ui = await nestedPivot(view, origin), before = await ui.document();
  const selected = async (row:number,col:number,target:string,ranges:string, value?: string) => {
    await cellMenu(view,row,col); await ui.wait(`!!document.querySelector('[data-testid="workbook-context-pivotSelection-trigger"]')`);
    await view.click('[data-testid="workbook-context-pivotSelection-trigger"]');
    await ui.wait(`!!document.querySelector('[data-testid="workbook-context-pivot.select.${target}"]')`);
    await view.evaluate(`document.querySelector('[data-testid="workbook-context-pivot.select.${target}"]').scrollIntoView({block:'nearest'})`);
    await view.click(`[data-testid="workbook-context-pivot.select.${target}"]`);
    await ui.wait(`!document.querySelector('[data-testid="workbook-context-menu"]')`);
    expect(await view.evaluate(`document.activeElement?.getAttribute('data-testid')`)).toBe('workbook-grid');
    if (value !== undefined) await ui.value(value);
    await ui.button('Conditional formatting'); await ui.button('New rule');
    await ui.wait(`document.querySelector('input[aria-label="Apply to range"]')?.value`,ranges);
    await view.click('[role="complementary"][aria-label="Conditional formatting"] button[aria-label="Close inspector"]');
  };
  await selected(2,2,'values','C2:C5','10'); expect(await ui.document()).toEqual(before);
  await ui.goTo('A1'); await layout(view,ui,'compact'); const compact = await ui.document();
  await selected(2,1,'values','B3:B4, B6:B7'); expect(await ui.document()).toEqual(compact);
  await selected(2,1,'report','A1:B7');
  await selected(2,1,'labels','A1:B1, A2:A7');
  expect(await ui.document()).toEqual(compact); await ui.reload();
}
export async function exercisePivotDuplicate(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view,origin); await ui.paste(simple); await ui.goTo('A1:C3'); await ui.create();
  const before = await ui.document(), original = Object.values(before.pivotTables)[0]!;
  const duplicate = '[data-testid="workbook-pivot-duplicate"]'; await view.click(`${duplicate} summary`);
  expect(await view.evaluate(`Array.from(document.querySelector('${duplicate}').querySelectorAll('input')).at(-1).value`)).toBe('A6');
  await ui.button('Duplicate',duplicate); await ui.saved();
  const after = await ui.document(), reports = Object.values(after.pivotTables), copy = reports.find(report => report.id !== original.id)!;
  expect(reports).toHaveLength(2); expect(copy).toMatchObject({sourceId:original.sourceId,sheetId:original.sheetId,anchor:{row:5,col:0},definition:original.definition});
  expect(copy.name).not.toBe(original.name); expect(Object.keys(after.pivotSources)).toHaveLength(1);
  await ui.wait(`document.querySelector('[data-testid="workbook-pivot-name"]')?.value`,copy.name);
  await ui.history(before,after);
  await ui.goTo('A6'); await ui.wait(`document.querySelector('[data-testid="workbook-pivot-name"]')?.value`,copy.name);
  if (!await view.evaluate(`document.querySelector('${presentation}')?.open`)) await view.click(`${presentation} summary`);
  await ui.select('[data-testid="workbook-pivot-report-layout"]','compact');
  const changed = await ui.document(); expect(changed.pivotTables[original.id]).toEqual(original);
  expect(changed.pivotTables[copy.id]!.definition.reportLayout).toBe('compact'); expect(Object.keys(changed.pivotSources)).toHaveLength(1);
  await ui.reload();
}

const calculationLabels = ['No calculation','% of Grand Total','% of Row Total','% of Column Total','% of Parent Row Total','% of Parent Column Total','Difference From','% Difference From','Running Total','% Running Total','Rank Smallest to Largest','Rank Largest to Smallest'];
async function measureCalculation(view:Bun.WebView,ui:PivotBrowser,index:number,caption:string,kind:string) {
  const report=Object.values((await ui.document()).pivotTables)[0]!,measure=report.definition.measures[index]!;
  const editor=`[data-testid="workbook-pivot-measure-${measure.id}"]`,calculation=`[data-testid="workbook-pivot-calculation-${measure.id}"] select`;
  await view.evaluate(`document.querySelector('${editor} summary').scrollIntoView({block:'center'})`);
  await view.click(`${editor} summary`);await ui.wait(`!!document.querySelector('${calculation}')`);
  expect(await view.evaluate(`Array.from(document.querySelector('${calculation}').options).map(option=>option.textContent.trim())`)).toEqual(calculationLabels);
  await ui.input(`${editor} form input`,caption);
  await ui.button('Apply',`${editor} form`);
  await ui.saved();expect((await ui.document()).pivotTables[report.id]!.definition.measures[index]!.caption).toBe(caption);
  await ui.select(calculation,kind);
  await ui.wait(`document.querySelector('${calculation}')?.value`,kind);
  await ui.wait(`!document.querySelector('[data-testid="workbook-pivot-panel"] fieldset').disabled`);
  const next=(await ui.document()).pivotTables[report.id]!.definition.measures[index]!;
  expect(next).toMatchObject({id:measure.id,sourceFieldId:measure.sourceFieldId,caption,summarizeBy:'sum',valueCalculation:{kind}});
  await view.click(`${editor} summary`);await view.click(`${editor} summary`);
  await ui.wait(`document.querySelector('${calculation}')?.value`,kind);
  expect((await ui.document()).results.pivots[report.id]!.result.measures[index]!.displayFormat).toBe('0.00%');
  return measure.id;
}
function resultFinder(doc:Awaited<ReturnType<PivotBrowser['document']>>) {
  const report=Object.values(doc.pivotTables)[0]!,result=doc.results.pivots[report.id]!.result;
  return (measureIndex:number,row:string[],column:string[],role?:string,group=false)=>{
    const cell=(group?result.groupCells:result.cells).find(cell=>cell.coordinates.measureId===report.definition.measures[measureIndex]!.id
      &&(!role||cell.role===role)&&JSON.stringify(cell.coordinates.row.map(member=>member.value))===JSON.stringify(row)
      &&JSON.stringify(cell.coordinates.column.map(member=>member.value))===JSON.stringify(column));
    const value=plain(cell?.value);return typeof value==='number'?Math.round(value*1e6)/1e6:value;
  };
}
export async function exercisePivotIndependentMeasures(view:Bun.WebView,origin:string) {
  const ui=await openPivotBrowser(view,origin);await ui.paste(simple);await ui.goTo('A1:C3');await ui.create();
  const before=await ui.document(),original=Object.values(before.pivotTables)[0]!;
  expect(await view.evaluate(`Array.from(document.querySelector('select[aria-label="Add to… Sales"]').options).map(option=>option.textContent.trim())`))
    .toEqual(['Add to…','Filters','Columns','Rows','Values (add another)']);
  await ui.select('select[aria-label="Add to… Sales"]','values');
  const added=await ui.document(),report=added.pivotTables[original.id]!;
  expect(report.definition.measures).toHaveLength(3);expect(report.definition.measures.slice(0,2)).toEqual(original.definition.measures);
  expect(report.definition.measures[2]!.sourceFieldId).toBe(report.definition.measures[1]!.sourceFieldId);
  expect(new Set(report.definition.measures.map(measure=>measure.id)).size).toBe(3);
  expect(new Set(report.definition.measures.map(measure=>measure.caption)).size).toBe(3);
  expect(await ui.read(snapshot=>({end:snapshot.pivotReports()[0]!.range!.end,header:plain(snapshot.cell(report.sheetId,{row:0,col:3})?.value),value:plain(snapshot.cell(report.sheetId,{row:1,col:3})?.value)})))
    .toEqual({end:{row:3,col:3},header:report.definition.measures[2]!.caption,value:20});
  await ui.history(before,added);
  await measureCalculation(view,ui,2,'% of Grand Total','percentOfGrandTotal');
  const calculated=await ui.document();expect(calculated.pivotTables[report.id]!.definition.measures.slice(0,2)).toEqual(original.definition.measures);
  expect(await ui.read(snapshot=>({values:[[1,2],[1,3],[2,3],[3,3]].map(([row,col])=>plain(snapshot.cell(report.sheetId,{row:row!,col:col!})?.value)),format:snapshot.cell(report.sheetId,{row:1,col:3})?.format?.displayFormat})))
    .toEqual({values:[20,0.4,0.6,1],format:'0.00%'});
  await ui.reload();
}
export async function exercisePivotRowColumnPercentages(view:Bun.WebView,origin:string) {
  const ui=await openPivotBrowser(view,origin);await ui.paste('Region\tProduct\tSales\nEast\tA\t20\nEast\tB\t30\nWest\tA\t50');await ui.goTo('A1:C4');await ui.create();
  await ui.move('Product','columns');await ui.select('select[aria-label="Add to… Sales"]','values');await ui.select('select[aria-label="Add to… Sales"]','values');
  const before=await ui.document(),report=Object.values(before.pivotTables)[0]!;
  expect(report.definition.rowFieldIds).toHaveLength(1);expect(report.definition.columnFieldIds).toHaveLength(1);expect(report.definition.measures).toHaveLength(3);
  await measureCalculation(view,ui,1,'% of Row Total','percentOfRowTotal');
  await measureCalculation(view,ui,2,'% of Column Total','percentOfColumnTotal');
  const after=await ui.document(),find=resultFinder(after);
  expect(after.pivotTables[report.id]!.definition.measures[0]).toEqual(report.definition.measures[0]);
  expect([find(0,['East'],['A']),find(1,['East'],['A']),find(1,['East'],['B']),find(1,['West'],['A']),find(1,['East'],[],'rowGrandTotal'),
    find(2,['East'],['A']),find(2,['West'],['A']),find(2,['East'],['B']),find(2,[],['A'],'columnGrandTotal')])
    .toEqual([20,0.4,0.6,1,1,0.285714,0.714286,1,1]);
  await ui.reload();
}
export async function exercisePivotParentPercentages(view:Bun.WebView,origin:string) {
  const ui=await openPivotBrowser(view,origin);await ui.paste('Region\tCity\tYear\tQuarter\tSales\nEast\tBoston\tFY25\tQ1\t10\nEast\tBoston\tFY25\tQ2\t30\nEast\tBoston\tFY26\tQ1\t10\nEast\tCambridge\tFY25\tQ1\t10\nWest\tMiami\tFY25\tQ1\t40');
  await ui.goTo('A1:E6');await ui.create();await ui.move('Year','columns');await ui.move('Quarter','columns');
  await ui.select('select[aria-label="Add to… Sales"]','values');await ui.select('select[aria-label="Add to… Sales"]','values');
  const before=await ui.document(),report=Object.values(before.pivotTables)[0]!;
  expect(report.definition.rowFieldIds).toHaveLength(2);expect(report.definition.columnFieldIds).toHaveLength(2);expect(report.definition.measures).toHaveLength(3);
  await measureCalculation(view,ui,1,'% of Parent Row Total','percentOfParentRowTotal');
  await measureCalculation(view,ui,2,'% of Parent Column Total','percentOfParentColumnTotal');
  const after=await ui.document(),find=resultFinder(after);
  expect(after.pivotTables[report.id]!.definition.measures[0]).toEqual(report.definition.measures[0]);
  expect([find(0,['East','Boston'],['FY25','Q1']),find(1,['East','Boston'],['FY25','Q1']),find(2,['East','Boston'],['FY25','Q1']),
    find(1,['East','Boston'],[],'rowGrandTotal'),find(2,[],['FY25','Q1'],'columnGrandTotal'),find(1,['East'],['FY25'],undefined,true),find(2,['East'],['FY25'],undefined,true)])
    .toEqual([10,0.5,0.25,0.833333,0.666667,0.555556,0.833333]);
  await ui.reload();
}

export const pivotBasicScenarios = [
  ["creates a PivotTable with every field area empty", 900, exerciseEmptyPivot],
  ["expands the destination worksheet when a PivotTable grows past its edge", 700, exercisePivotSheetGrowth],
  ["expands and collapses PivotTable row members in a real browser", 900, exercisePivotRowMembers],
  ["expands and collapses PivotTable column members in a real browser", 900, exercisePivotColumnMembers],
  ["keeps PivotTable value conditional formats attached to their semantic measure", 900, exercisePivotConditionalScope],
  ["selects semantic PivotTable values across report-layout changes", 900, exercisePivotRegionSelection],
  ["duplicates a PivotTable as an independent report with a shared source", 900, exercisePivotDuplicate],
  ["switches PivotTable report layouts in a real browser", 900, exercisePivotLayouts],
  ["adds the same source field as independent PivotTable value measures", 900, exercisePivotIndependentMeasures],
  ["shows PivotTable values as percent of row and column totals", 900, exercisePivotRowColumnPercentages],
  ["shows PivotTable values as percent of parent row and column totals", 900, exercisePivotParentPercentages],
] as const;
