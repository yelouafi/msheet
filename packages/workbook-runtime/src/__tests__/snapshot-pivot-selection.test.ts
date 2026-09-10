import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {createWorkbookSnapshot} from "../create-workbook-snapshot";
import {createFormulaEnvironment} from "../formula-environment";
import {resolveCalculationLimits} from "../model/calculation-limits";
async function fixture() {
  const runtime = new WorkbookRuntime({rows:40,cols:20}, error => {throw error;});
  await runtime.execute({kind:"cells.write",sheetId:"sheet-1",writes:[["Region","City","Sales"],["East","Boston","20"],["East","Cambridge","10"],["West","Miami","30"]]
    .flatMap((values,row) => values.map((input,col) => ({row,col,input})))});
  await runtime.execute({kind:"pivot.create",name:"Report",sheetId:"sheet-1",anchor:{row:10,col:5},
    source:{kind:"range",sheetId:"sheet-1",range:{start:{row:0,col:0},end:{row:3,col:2}},fieldIds:["region","city","sales"],refreshPolicy:"manual"},
    definition:{rowFieldIds:["region","city"],columnFieldIds:[],filters:[],measures:[{id:"sales",sourceFieldId:"sales",caption:"Sales",summarizeBy:"sum"}]}});
  return runtime;
}
it("projects retained report, label and value regions through layout and placement changes", async () => {
  const runtime=await fixture(), before=runtime.snapshot();
  expect(before.pivotSelectionRanges('pivot-1','values')).toEqual([{start:{row:11,col:7},end:{row:14,col:7}}]);
  const definition=before.pivotEditor('pivot-1')!.report.definition;
  await runtime.execute({kind:'pivot.setDefinitions',updates:[{pivotId:'pivot-1',definition:{...definition,reportLayout:'compact'}}]});
  const compact=runtime.snapshot(), values=compact.pivotSelectionRanges('pivot-1','values');
  expect(values).toEqual([{start:{row:12,col:6},end:{row:13,col:6}},{start:{row:15,col:6},end:{row:16,col:6}}]);
  expect(compact.pivotSelectionRanges('pivot-1','report')).toEqual([{start:{row:10,col:5},end:{row:16,col:6}}]);
  expect(Object.isFrozen(values)).toBe(true);expect(Object.isFrozen(values[0].start)).toBe(true);
  await runtime.execute({kind:'cells.write',sheetId:'sheet-1',writes:[{row:1,col:1,input:'Changed source'}]});
  expect(runtime.snapshot().pivotSelectionRanges('pivot-1','values')).toEqual(values);
  await runtime.execute({kind:'pivot.setPlacements',updates:[{pivotId:'pivot-1',sheetId:'sheet-1',anchor:{row:20,col:8}}]});
  expect(runtime.snapshot().pivotSelectionRanges('pivot-1','values')).toEqual([{start:{row:22,col:9},end:{row:23,col:9}},{start:{row:25,col:9},end:{row:26,col:9}}]);
  expect(compact.pivotSelectionRanges('pivot-1','values')).toEqual(values);
  expect(before.pivotSelectionRanges('pivot-1','values')).toEqual([{start:{row:11,col:7},end:{row:14,col:7}}]);
  expect(runtime.snapshot().pivotSelectionRanges('__proto__','values')).toEqual([]);
  expect(() => runtime.snapshot().pivotSelectionRanges('pivot-1','bogus' as 'values')).toThrow('Unknown');
  runtime.dispose();
});
it("does not cache partial work and charges bounded cached range materialization", async () => {
  const runtime=await fixture(), version=runtime.read(), environment=createFormulaEnvironment([]);
  const limited=createWorkbookSnapshot(version,resolveCalculationLimits({maxCellReads:2}),environment);
  expect(() => limited.pivotSelectionRanges('pivot-1','labels')).toThrow('maxCellReads');
  const complete=runtime.snapshot().pivotSelectionRanges('pivot-1','labels');expect(complete.length).toBeGreaterThan(1);
  const cached=createWorkbookSnapshot(version,resolveCalculationLimits({maxCellReads:1,maxMaterializedCells:complete.length}),environment);
  expect(cached.pivotSelectionRanges('pivot-1','labels')).toEqual(complete);
  const short=createWorkbookSnapshot(version,resolveCalculationLimits({maxMaterializedCells:1}),environment);
  expect(() => short.pivotSelectionRanges('pivot-1','labels')).toThrow('maxMaterializedCells');
  expect(runtime.read()).toBe(version);runtime.dispose();
});

it("reads selected member identities from retained layouts and rejects mixed cells", async () => {
  const runtime = await fixture();
  try {
    const snapshot = runtime.snapshot(), range = {start:{row:11,col:6},end:{row:13,col:6}};
    const selected = snapshot.pivotSelectedMembers("pivot-1", [range])!;
    expect(selected).toMatchObject({fieldId:"city",axis:"row",members:[{value:"Boston"},{value:"Cambridge"},{value:"Miami"}]});
    expect(new Set(selected.members.map(member=>member.id)).size).toBe(3);
    expect(Object.isFrozen(selected.members)).toBe(true);
    expect(snapshot.pivotSelectedMembers("pivot-1", [range,range])).toEqual(selected);
    for (const invalid of [{start:{row:10,col:6},end:{row:13,col:6}}, {start:{row:11,col:5},end:{row:13,col:6}},
      {start:{row:11,col:7},end:{row:13,col:7}}, {start:{row:14,col:5},end:{row:14,col:5}}, {start:{row:0,col:0},end:{row:1,col:0}}]) {
      expect(snapshot.pivotSelectedMembers("pivot-1", [invalid])).toBeNull();
    }
    expect(snapshot.pivotSelectedMembers("missing", [range])).toBeNull();
    expect(snapshot.pivotSelectedMembers("pivot-1", [])).toBeNull();
    expect(()=>snapshot.pivotSelectedMembers("pivot-1", [{...range,sheet:"Other"}])).toThrow();
    expect(()=>snapshot.pivotSelectedMembers("pivot-1", [{start:{row:-1,col:0},end:{row:0,col:0}}])).toThrow();
    await runtime.execute({kind:"cells.write",sheetId:"sheet-1",writes:[{row:1,col:1,input:"Changed"}]});
    expect(runtime.snapshot().pivotSelectedMembers("pivot-1", [range])).toEqual(selected);
    await runtime.execute({kind:"pivot.setPlacements",updates:[{pivotId:"pivot-1",sheetId:"sheet-1",anchor:{row:20,col:8}}]});
    expect(runtime.snapshot().pivotSelectedMembers("pivot-1", [{start:{row:21,col:9},end:{row:23,col:9}}])).toEqual(selected);
    expect(snapshot.pivotSelectedMembers("pivot-1", [range])).toEqual(selected);
  } finally {runtime.dispose();}
});
it("charges selected-member index creation and cached lookup without publishing partial indexes", async () => {
  const runtime = await fixture();
  try {
    const version=runtime.read(), environment=createFormulaEnvironment([]), range={start:{row:11,col:6},end:{row:13,col:6}};
    const limited=createWorkbookSnapshot(version,resolveCalculationLimits({maxCellReads:3}),environment);
    expect(()=>limited.pivotSelectedMembers("pivot-1",[range])).toThrow("maxCellReads");
    const selected=runtime.snapshot().pivotSelectedMembers("pivot-1",[range]);expect(selected?.members).toHaveLength(3);
    expect(()=>limited.pivotSelectedMembers("pivot-1",[range])).toThrow("maxCellReads");
    const short=createWorkbookSnapshot(version,resolveCalculationLimits({maxMaterializedCells:1}),environment);
    expect(()=>short.pivotSelectedMembers("pivot-1",[range])).toThrow("maxMaterializedCells");
    expect(runtime.read()).toBe(version);
  } finally {runtime.dispose();}
});

it("keeps field identities distinct in compact rows and column member headers", async () => {
  const runtime=await fixture();
  try {
    const initial=runtime.snapshot().pivotEditor("pivot-1")!.report.definition;
    for(const [definition,axis] of [[{...initial,reportLayout:"compact"},"row"],[{...initial,columnFieldIds:["city"],rowFieldIds:["region"]},"column"]] as const) {
      expect((await runtime.execute({kind:"pivot.setDefinitions",updates:[{pivotId:"pivot-1",definition}]})).status).toBe("committed");
      const report=runtime.read().state.document.pivotTables["pivot-1"]!,layout=runtime.read().state.calculation.pivots["pivot-1"]!.layout;
      const ranges=layout.cells.filter(cell=>cell.fieldId==="city"&&cell.role===(axis==="row"?"rowMember":"columnMember")).map(cell=>{
        const coordinate={row:report.anchor.row+cell.offset.row,col:report.anchor.col+cell.offset.col};return {start:coordinate,end:coordinate};
      });
      expect(runtime.snapshot().pivotSelectedMembers("pivot-1",ranges)).toMatchObject({fieldId:"city",axis,members:[{value:"Boston"},{value:"Cambridge"},{value:"Miami"}]});
    }
  } finally {runtime.dispose();}
});
