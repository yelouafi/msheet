import {expect,it,vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime,loadWorkbookRuntime} from "../index";
const probe={locale:"fr-FR",decimalSeparator:",",thousandsSeparator:".",dateOrderPreference:"dmy" as const};
const sheetId="sheet-1",origin={row:0,col:0},range={start:origin,end:origin};

it.each([
  {locale: "en-US", decimalSeparator: ".", thousandsSeparator: ","},
  probe,
])("$locale loc21 publishes month-name partial-date criteria using the captured clock", async settings => {
  vi.useFakeTimers({toFake: ["Date"]});
  vi.setSystemTime(new Date("2026-11-05T12:00:00Z"));
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS, settings}, () => {});
  try {
    const separator = settings.decimalSeparator === "," ? ";" : ",";
    expect(await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 11, col: 1, input: `=DATE(YEAR(TODAY())${separator}2${separator}1)`},
      {row: 12, col: 1, input: "'1-Feb"},
      {row: 0, col: 2, input: `=COUNTIF(B12${separator}"1-Feb")`},
      {row: 1, col: 2, input: `=COUNTIF(B12${separator}">=1-Feb")`},
      {row: 2, col: 2, input: `=COUNTIF(B13${separator}"1-Feb")`},
    ]})).toMatchObject({status: "committed"});
    const snapshot = runtime.snapshot();
    expect(snapshot.cell(sheetId, {row: 11, col: 1})?.value).toEqual({kind: "number", value: 46054});
    expect(snapshot.cell(sheetId, {row: 12, col: 1})?.value).toBe("1-Feb");
    expect([0, 1, 2].map(row => snapshot.cell(sheetId, {row, col: 2})?.value)).toEqual([
      {kind: "number", value: 1}, {kind: "number", value: 1}, {kind: "number", value: 1},
    ]);
  } finally {runtime.dispose(); vi.useRealTimers();}
});

it("rejects entries for a decimal DV bound formula returning empty text (Excel unprobed)", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS, settings: probe}, () => {});
  try {
    expect(await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [range], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "lessThan",
        operand: {kind: "formula", formula: '=""'}},
    }})).toMatchObject({status: "committed"});
    const before = runtime.snapshot();
    expect(before.document().sheets[sheetId].dataValidationRules).toHaveLength(1);
    for (const input of ["-1", "0", "2,4", "'text"]) {
      expect(await runtime.execute({kind: "cells.edit", sheetId, ...origin, input}))
        .toMatchObject({status: "rejected", code: "dataValidation"});
      expect(runtime.snapshot()).toBe(before);
      expect(runtime.snapshot().cell(sheetId, origin)).toBeUndefined();
    }
  } finally {runtime.dispose();}
});

it("publishes NUMBERVALUE results with resolved empty grouping", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    expect(await runtime.execute({kind: "workbook.setSettings", settings: {
      locale: "en-US", decimalSeparator: ",", thousandsSeparator: "",
    }})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "cells.write", sheetId, writes: [
      {...origin, input: '=NUMBERVALUE(2.5)'},
      {row: 1, col: 0, input: '=NUMBERVALUE("2,5")'},
    ]})).toMatchObject({status: "committed"});
    expect([0, 1].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.value))
      .toEqual([{kind: "number", value: 2.5}, {kind: "number", value: 2.5}]);
  } finally {runtime.dispose();}
});

it("enforces a decimal DV threshold returned as locale numeric text", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS, settings: probe}, () => {});
  try {
    expect(await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [range], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "lessThan",
        operand: {kind: "formula", formula: '="2,5"'}},
    }})).toMatchObject({status: "committed"});
    expect(runtime.snapshot().document().sheets[sheetId].dataValidationRules).toHaveLength(1);
    expect(await runtime.execute({kind: "cells.edit", sheetId, ...origin, input: "2,4"}))
      .toMatchObject({status: "committed"});
    const before = runtime.snapshot();
    expect(before.cell(sheetId, origin)?.value).toEqual({kind: "number", value: 2.4});
    for (const input of ["2,5", "2,6"]) {
      expect(await runtime.execute({kind: "cells.edit", sheetId, ...origin, input}))
        .toMatchObject({status: "rejected", code: "dataValidation"});
      expect(runtime.snapshot()).toBe(before);
    }
  } finally {runtime.dispose();}
});

it("numeric DV formula operands use captured November 2026 evaluation time", async () => {
  vi.useFakeTimers({toFake: ["Date"]});
  vi.setSystemTime(new Date("2026-11-05T12:00:00Z"));
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS, settings: probe}, () => {});
  try {
    expect(await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [range], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "lessThanOrEqual",
        operand: {kind: "formula", formula: '="1-Feb"'}},
    }})).toMatchObject({status: "committed"});
    expect(runtime.snapshot().document().sheets[sheetId].dataValidationRules).toHaveLength(1);
    expect(await runtime.execute({kind: "cells.edit", sheetId, ...origin, input: "46000"}))
      .toMatchObject({status: "committed"});
    const before = runtime.snapshot();
    expect(new Date(before.document().results.evaluation.time).toISOString()).toBe("2026-11-05T12:00:00.000Z");
    expect(before.cell(sheetId, origin)?.value).toEqual({kind: "number", value: 46000});
    // The text operand is 46054 (1 February 2026), rather than a later wall-clock year.
    expect(await runtime.execute({kind: "cells.edit", sheetId, ...origin, input: "47000"}))
      .toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().cell(sheetId, origin)?.value).toEqual({kind: "number", value: 46000});
  } finally {runtime.dispose(); vi.useRealTimers();}
});

it.each([
  {locale: "en-US", decimalSeparator: ".", thousandsSeparator: ","},
  probe,
])("$locale LCM skips text through evaluated INDEX, defined-name and INDIRECT references", async settings => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS, settings}, () => {});
  try {
    expect(await runtime.execute({kind: "name.setRange", name: "Factors", sheetId,
      start: origin, end: {row: 2, col: 0}})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "cells.write", sheetId, writes: [
      {...origin, input: "'4"}, {row: 1, col: 0, input: "'6"}, {row: 2, col: 0, input: "2"},
      {row: 0, col: 1, input: settings.decimalSeparator === "," ? "=LCM(INDEX(A1:A3;0))" : "=LCM(INDEX(A1:A3,0))"},
      {row: 1, col: 1, input: "=LCM(Factors)"},
      {row: 2, col: 1, input: '=LCM(INDIRECT("A1:A3"))'},
    ]})).toMatchObject({status: "committed"});
    expect([0, 1, 2].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.value))
      .toEqual(["4", "6", {kind: "number", value: 2}]);
    expect([0, 1, 2].map(row => runtime.snapshot().cell(sheetId, {row, col: 1})?.value))
      .toEqual([{kind: "number", value: 2}, {kind: "number", value: 2}, {kind: "number", value: 2}]);
  } finally {runtime.dispose();}
});

it("loc20 publishes blank formula results as zero while preserving blankness inside formulas",async()=>{
 const runtime=createWorkbookRuntime({formulaFunctionPacks:FORMULA_FUNCTION_PACKS},()=>{});
 try {
  // IFNA follows the owner's IFERROR ruling; it was not separately probed.
  const formulas=['=IFERROR(1/0,A20)','=IFNA(NA(),A20)','=IF(TRUE,A20)',
   '=IFERROR(1/0,A20)+1','=IFNA(NA(),A20)+1','=IF(TRUE,A20)+1',
   '=CHOOSE(1,A20)+1','=INDEX(A20:A21,1)+1',
   '=ISNUMBER(IF(TRUE,A20))','=LEN(IFERROR(1/0,A20))','=LEN(IFNA(NA(),A20))',
   '=IFERROR(1/0,"")+1'];
  expect(await runtime.execute({kind:"cells.write",sheetId,writes:formulas.map((input,row)=>({row,col:1,input}))})).toMatchObject({status:"committed"});
  expect(formulas.map((_formula,row)=>runtime.snapshot().cell(sheetId,{row,col:1})?.value)).toEqual([
   {kind:'number',value:0},{kind:'number',value:0},{kind:'number',value:0},
   {kind:'number',value:1},{kind:'number',value:1},{kind:'number',value:1},
   {kind:'number',value:1},{kind:'number',value:1},false,
   {kind:'number',value:0},{kind:'number',value:0},expect.objectContaining({type:'#VALUE!'}),
  ]);
  expect(runtime.snapshot().cell(sheetId,{row:19,col:0})).toBeUndefined();
 } finally {runtime.dispose()}
});

it("settings recalculation publishes both conversion directions and retains the previous snapshot",async()=>{
 const runtime=createWorkbookRuntime({formulaFunctionPacks:FORMULA_FUNCTION_PACKS,settings:{locale:"en-US",decimalSeparator:".",thousandsSeparator:","}},()=>{});
 try {
  expect(await runtime.execute({kind:"cells.write",sheetId,writes:[{row:0,col:0,input:'=2.5&""'},{row:1,col:0,input:'="2,5"*1'}]})).toMatchObject({status:"committed"});
  const before=runtime.snapshot();
  expect([0,1].map(row=>before.cell(sheetId,{row,col:0})?.value)).toEqual(['2.5',expect.objectContaining({type:'#VALUE!'})]);
  expect(await runtime.execute({kind:"workbook.setSettings",settings:probe})).toMatchObject({status:"committed"});
  expect([0,1].map(row=>runtime.snapshot().cell(sheetId,{row,col:0})?.value)).toEqual(['2,5',{kind:'number',value:2.5}]);
  expect(before.cell(sheetId,origin)?.value).toBe('2.5');
  expect(await runtime.execute({kind:"workbook.setSettings",settings:{locale:"en-US",decimalSeparator:".",thousandsSeparator:","}})).toMatchObject({status:"committed"});
  expect([0,1].map(row=>runtime.snapshot().cell(sheetId,{row,col:0})?.value)).toEqual(['2.5',expect.objectContaining({type:'#VALUE!'})]);
 } finally {runtime.dispose()}
});

it("CF expressions and DV custom formulas use the workbook conversion and numeric text operands",async()=>{
 const runtime=createWorkbookRuntime({formulaFunctionPacks:FORMULA_FUNCTION_PACKS,settings:probe},()=>{});
 try {
  expect(await runtime.execute({kind:"cells.write",sheetId,writes:[{...origin,input:"'2,5"},{row:0,col:1,input:'2,5'}]})).toMatchObject({status:"committed"});
  expect(await runtime.execute({kind:"conditionalFormat.create",sheetId,definition:{ranges:[range],condition:{type:"formula",formula:'=A1*1>2'},format:{bold:true}}})).toMatchObject({status:"committed"});
  expect(await runtime.execute({kind:"conditionalFormat.create",sheetId,definition:{ranges:[range],condition:{type:"formula",formula:'=B1&""="2,5"'},format:{italic:true}}})).toMatchObject({status:"committed"});
  expect(runtime.snapshot().document().sheets[sheetId].conditionalFormats).toHaveLength(2);
  expect(runtime.snapshot().format(sheetId,origin).format).toMatchObject({bold:true,italic:true});
  expect(await runtime.execute({kind:"dataValidation.create",sheetId,definition:{ranges:[range],allowBlank:false,invalidBehavior:"reject",condition:{kind:"customFormula",formula:'=A1*1<3',formulaAnchor:origin}}})).toMatchObject({status:"committed"});
  expect(await runtime.execute({kind:"cells.edit",sheetId,...origin,input:"'2,6"})).toMatchObject({status:"committed"});
  const before=runtime.snapshot();
  expect(await runtime.execute({kind:"cells.edit",sheetId,...origin,input:"'3,5"})).toMatchObject({status:"rejected",code:"dataValidation"});
  expect(runtime.snapshot()).toBe(before);
  expect(runtime.snapshot().cell(sheetId,origin)?.value).toBe('2,6');
 } finally {runtime.dispose()}
});

it("native document reload replays partial month-name DATEVALUE with the saved evaluation time",async()=>{
 vi.useFakeTimers({toFake:["Date"]}); vi.setSystemTime(new Date('2026-11-05T12:00:00Z'));
 const runtime=createWorkbookRuntime({formulaFunctionPacks:FORMULA_FUNCTION_PACKS,settings:probe},()=>{});
 try {
  expect(await runtime.execute({kind:"cells.write",sheetId,writes:[{...origin,input:'=DATEVALUE("1-Feb")'}]})).toMatchObject({status:"committed"});
  expect(runtime.snapshot().cell(sheetId,origin)?.value).toEqual({kind:'number',value:46054});
  const document=JSON.parse(JSON.stringify(runtime.snapshot().document()));
  vi.setSystemTime(new Date('2030-11-05T12:00:00Z'));
  const loaded=loadWorkbookRuntime(document,{formulaFunctionPacks:FORMULA_FUNCTION_PACKS},()=>{});
  expect(loaded.status).toBe('loaded');
  if(loaded.status !== 'loaded') throw Error('Expected native reload');
  try {expect(loaded.runtime.snapshot().cell(sheetId,origin)?.value).toEqual({kind:'number',value:46054});}
  finally {loaded.runtime.dispose()}
 } finally {runtime.dispose();vi.useRealTimers()}
});

it.each([
 {decimalSeparator:'22'}, {decimalSeparator:'2'}, {decimalSeparator:'+'}, {decimalSeparator:'-'}, {decimalSeparator:'%'},
 {decimalSeparator:'('}, {decimalSeparator:')'}, {decimalSeparator:'/'}, {decimalSeparator:':'}, {decimalSeparator:'e'}, {decimalSeparator:'E'},
 {decimalSeparator:' '}, {decimalSeparator:'\u00a0'}, {decimalSeparator:'\u202f'}, {thousandsSeparator:'22'}, {thousandsSeparator:'2'},
 {thousandsSeparator:'+'}, {thousandsSeparator:'-'}, {thousandsSeparator:'e'}, {thousandsSeparator:'E'},
 {decimalSeparator:',',thousandsSeparator:','},
])("rejects explicit invalid separators atomically %j",async settings=>{
 const runtime=createWorkbookRuntime({},()=>{});
 try {const before=runtime.snapshot();expect(await runtime.execute({kind:'workbook.setSettings',settings})).toMatchObject({status:'rejected'});expect(runtime.snapshot()).toBe(before);}
 finally {runtime.dispose()}
});
it.each(['',' ','\u00a0','\u202f',"'"])("allows explicit grouping %j and auto decimal",async thousandsSeparator=>{
 const runtime=createWorkbookRuntime({},()=>{});
 try {expect(await runtime.execute({kind:'workbook.setSettings',settings:{locale:'fr-FR',decimalSeparator:'',thousandsSeparator}})).toMatchObject({status:'committed'});expect(runtime.snapshot().settings).toMatchObject({decimalSeparator:'',thousandsSeparator});}
 finally {runtime.dispose()}
});

it.each([
 ["2026-12-31T12:00:00Z",46054], ["2027-01-01T12:00:00Z",46419],
] as const)("L2b1 cell, CF and DV agree on captured evaluation.time at %s", async(time,partial)=>{
 vi.useFakeTimers({toFake:["Date"]});vi.setSystemTime(new Date(time));
 const runtime=createWorkbookRuntime({formulaFunctionPacks:FORMULA_FUNCTION_PACKS,settings:probe},()=>{});
 try{
  expect(await runtime.execute({kind:"cells.write",sheetId,writes:[
   {...origin,input:'="31/12/2022"+0'}, {row:1,col:0,input:'="1-Feb"+0'},
  ]})).toMatchObject({status:"committed"});
  const formula=`=AND("31/12/2022"+0=44926,"1-Feb"+0=${partial})`;
  expect(await runtime.execute({kind:"conditionalFormat.create",sheetId,definition:{ranges:[range],condition:{type:"formula",formula},format:{bold:true}}})).toMatchObject({status:"committed"});
  expect(await runtime.execute({kind:"dataValidation.create",sheetId,definition:{ranges:[range],allowBlank:false,invalidBehavior:"reject",condition:{kind:"customFormula",formula,formulaAnchor:origin}}})).toMatchObject({status:"committed"});
  const snapshot=runtime.snapshot();
  expect(snapshot.document().results.evaluation.time).toBe(new Date(time).getTime());
  expect([0,1].map(row=>snapshot.cell(sheetId,{row,col:0})?.value)).toEqual([{kind:"number",value:44926},{kind:"number",value:partial}]);
  expect(snapshot.document().sheets[sheetId].conditionalFormats).toHaveLength(1);
  expect(snapshot.document().sheets[sheetId].dataValidationRules).toHaveLength(1);
  // Read after changing the wall clock: CF must keep this snapshot's time.
  vi.setSystemTime(new Date("2030-01-01T12:00:00Z"));
  expect(snapshot.format(sheetId,origin).format?.bold).toBe(true);
  const loaded=loadWorkbookRuntime(JSON.parse(JSON.stringify(snapshot.document())),{formulaFunctionPacks:FORMULA_FUNCTION_PACKS},()=>{});
  expect(loaded.status).toBe("loaded");if(loaded.status!=="loaded")throw Error("Expected native reload");
  try{
   expect([0,1].map(row=>loaded.runtime.snapshot().cell(sheetId,{row,col:0})?.value)).toEqual([{kind:"number",value:44926},{kind:"number",value:partial}]);
   expect(loaded.runtime.snapshot().format(sheetId,origin).format?.bold).toBe(true);
  }finally{loaded.runtime.dispose();}
  vi.setSystemTime(new Date(time));
  expect(await runtime.execute({kind:"cells.edit",sheetId,...origin,input:"5"})).toMatchObject({status:"committed"});
  expect(runtime.snapshot().cell(sheetId,origin)?.value).toEqual({kind:"number",value:5});
 }finally{runtime.dispose();vi.useRealTimers();}
});

// Literal Excel loc21/23 oracles; differing DATEVALUE/criteria policies are deliberate.
// Exception: the "50%" year is msheet's current serial-0 answer (1899); Excel loc24 gives YEAR(0.5) = 1900
// (known gap: serial 0 is "1900-01-00" in Excel). Its days value matches Excel (loc24 DAYS("14:30","1") = -1).
it.each([
 {text:"5",value:5,year:1900,hour:0,days:4,date:null,criterion:1},
 {text:"€5",value:5,year:1900,hour:0,days:4,date:null,criterion:0},
 {text:"MAD5",value:5,year:1900,hour:0,days:4,date:null,criterion:1},
 {text:"50%",value:.5,year:1899,hour:12,days:-1,date:null,criterion:1},
 {text:"1.2345",value:12345,year:1933,hour:0,days:12344,date:null,criterion:1},
 {text:"31/12/2022",value:44926,year:2022,hour:0,days:44925,date:44926,criterion:1},
 {text:"1-Feb",value:46054,year:2026,hour:0,days:46053,date:46054,criterion:1},
] as const)("L2b1 shared consumer table publishes $text",async row=>{
 vi.useFakeTimers({toFake:["Date"]});vi.setSystemTime(new Date("2026-11-05T12:00:00Z"));
 const runtime=createWorkbookRuntime({formulaFunctionPacks:FORMULA_FUNCTION_PACKS,settings:{...probe,currencySymbol:"MAD"}},()=>{});
 try{
  const formulas=['=VALUE(A1)','=A1*1','=--A1',`=SUM("${row.text}")`,`=COUNT("${row.text}")`,
   '=COUNTIF(A2;A1)','=COUNTIF(A1;A2)','=YEAR(A1)','=HOUR(A1)','=DAYS(A1;"1")','=DATEVALUE(A1)'];
  expect(await runtime.execute({kind:"cells.write",sheetId,writes:[{row:0,col:0,input:`'${row.text}`},{row:1,col:0,input:String(row.value).replace('.',',')},
   ...formulas.map((input,index)=>({row:index,col:1,input}))]})).toMatchObject({status:"committed"});
  const snapshot=runtime.snapshot();
  expect(formulas.map((_,index)=>snapshot.cell(sheetId,{row:index,col:1})?.value)).toEqual([
   {kind:"number",value:row.value},{kind:"number",value:row.value},{kind:"number",value:row.value},{kind:"number",value:row.value},{kind:"number",value:1},
   {kind:"number",value:row.criterion},{kind:"number",value:1},{kind:"number",value:row.year},{kind:"number",value:row.hour},{kind:"number",value:row.days},
   row.date===null?expect.objectContaining({type:"#VALUE!"}):{kind:"number",value:row.date},
  ]);
 }finally{runtime.dispose();vi.useRealTimers();}
});

it("L2b1 CHOOSE and INDEX indexes use the shared value grammar",async()=>{
 const runtime=createWorkbookRuntime({formulaFunctionPacks:FORMULA_FUNCTION_PACKS,settings:probe},()=>{});
 try{
  const formulas=['=CHOOSE("€2";10;20)','=INDEX(A1:A2;"€2")','=CHOOSE("200%";10;20)'];
  expect(await runtime.execute({kind:"cells.write",sheetId,writes:[{row:0,col:0,input:"10"},{row:1,col:0,input:"20"},...formulas.map((input,row)=>({row,col:1,input}))]})).toMatchObject({status:"committed"});
  expect(formulas.map((_,row)=>runtime.snapshot().cell(sheetId,{row,col:1})?.value)).toEqual([{kind:"number",value:20},{kind:"number",value:20},{kind:"number",value:20}]);
 }finally{runtime.dispose();}
});

it.each([
 ["2027-01-01T00:30:00Z", 46054], ["2027-01-01T08:30:00Z", 46419],
] as const)("numeric partial-date native reload replays local captured year at %s", async (time, serial) => {
 vi.stubEnv("TZ", "America/Los_Angeles");
 vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date(time));
 const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS, settings: probe}, () => {});
 try {
  const formulas = ['="1/2"*1', '=VALUE("1/2")', '=DATEVALUE("1/2")', '=YEAR("1/2")',
   '=COUNTIF(A1;"1/2")', '=COUNTIF(A2;A1)'];
  expect(await runtime.execute({kind: "cells.write", sheetId, writes: [
   {row: 0, col: 0, input: String(serial)}, {row: 1, col: 0, input: "'1/2"},
   ...formulas.map((input, row) => ({row, col: 1, input})),
  ]})).toMatchObject({status: "committed"});
  const snapshot = runtime.snapshot();
  const expected = [{kind: "number", value: serial}, {kind: "number", value: serial}, {kind: "number", value: serial},
   {kind: "number", value: serial === 46054 ? 2026 : 2027}, {kind: "number", value: 1}, {kind: "number", value: 1}];
  expect(formulas.map((_, row) => snapshot.cell(sheetId, {row, col: 1})?.value)).toEqual(expected);
  expect(snapshot.cell(sheetId, {row: 1, col: 0})?.value).toBe("1/2");
  expect(snapshot.document().results.evaluation.time).toBe(new Date(time).getTime());
  const document = JSON.parse(JSON.stringify(snapshot.document()));
  vi.setSystemTime(new Date("2030-06-01T12:00:00Z"));
  const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error("Expected native reload");
  try {
   const replay = loaded.runtime.snapshot();
   expect(formulas.map((_, row) => replay.cell(sheetId, {row, col: 1})?.value)).toEqual(expected);
   expect(replay.document().results.evaluation.time).toBe(new Date(time).getTime());
  } finally {loaded.runtime.dispose();}
 } finally {runtime.dispose(); vi.useRealTimers(); vi.unstubAllEnvs();}
});

it("publishes formula temporal results alongside typed-input duration state", async () => {
 vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date("2026-11-05T12:00:00Z"));
 const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS, settings: probe}, () => {});
 try {
  const inputs = ["31.12.2022", "1/2", "2/2022", "25:00", "Feb-2"];
  expect(await runtime.execute({kind: "cells.write", sheetId, writes: [
   ...inputs.map((input, row) => ({row, col: 0, input})),
   {row: 0, col: 1, input: '=VALUE("31.12.2022")'}, {row: 1, col: 1, input: '=YEAR("31.12.2022")'},
   {row: 2, col: 1, input: '=DATEVALUE("25:00")'}, {row: 3, col: 1, input: '=TIMEVALUE("12:30:15,5")'},
   {row: 4, col: 1, input: '="1/2 25:00"*1'},
  ]})).toMatchObject({status: "committed"});
  const snapshot = runtime.snapshot();
  expect(inputs.map((_, row) => snapshot.cell(sheetId, {row, col: 0})?.value)).toEqual([
   {kind: "number", value: 44926}, "1/2", "2/2022", {kind: "number", value: 25/24}, "Feb-2",
  ]);
  expect([0,1,2].map(row => snapshot.cell(sheetId, {row, col: 1})?.value)).toEqual([
   expect.objectContaining({type: "#VALUE!"}), expect.objectContaining({type: "#VALUE!"}), {kind: "number", value: 1},
  ]);
  expect(snapshot.cell(sheetId, {row: 3, col: 1})?.value).toMatchObject({kind: "number", value: expect.closeTo(45015.5/86400, 10)});
  expect(snapshot.cell(sheetId, {row: 4, col: 1})?.value).toMatchObject({kind: "number", value: expect.closeTo(46055 + 1/24, 10)});
 } finally {runtime.dispose(); vi.useRealTimers();}
});
