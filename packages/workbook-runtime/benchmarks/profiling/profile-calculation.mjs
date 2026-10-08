import assert from 'node:assert/strict';
import fs from 'node:fs';
import {Session} from 'node:inspector';
import {PerformanceObserver} from 'node:perf_hooks';
import {prepareCalculation} from 'msheet-source:packages/workbook-runtime/src/features/calculation.ts';
import {createWorkbookFormulaEnvironment} from 'msheet-source:packages/workbook-runtime/src/captured-formula-function-packs.ts';
import {ownData} from 'msheet-source:packages/core/src/owned-data.ts';
import {CellEditor,readStoredCell} from 'msheet-source:packages/workbook-runtime/src/internal/cell-store.ts';
import {DEFAULT_CALCULATION_LIMITS,createCalculationBudget} from 'msheet-source:packages/workbook-runtime/src/model/calculation-limits.ts';
import {createEvaluationRandom} from 'msheet-source:packages/workbook-runtime/src/internal/evaluation-random.ts';
const shape=process.env.PROBE_SHAPE??'fanout',count=Number(process.env.PROBE_COUNT??10000),warmups=Number(process.env.PROBE_WARMUPS??3),iterations=Number(process.env.PROBE_ITERATIONS??10);
const sheetId='sheet-1',registry=createWorkbookFormulaEnvironment({}),settings=ownData({locale:'en-US',functionLanguage:'',dateOrderPreference:'browser',decimalSeparator:'',thousandsSeparator:'',currencySymbol:'',workbookName:null});
let evaluation=ownData({time:1700000000000,randomSeed:42});
const initialEvaluation=evaluation;
let previous={cells:{[sheetId]:null},programs:{[sheetId]:null},dependencies:{[sheetId]:null},readIndex:{},volatileFormulas:{[sheetId]:null},spillAnchors:{[sheetId]:null},formulaEvaluations:{[sheetId]:null}};
let authored=null,step=0;
function consume(plan){let r=plan.next();while(!r.done)r=plan.next();return r.value;}
function content(input){return input.startsWith('=')?{content:{kind:'formula',formula:input}}:{content:{kind:'literal',input,value:{kind:'number',value:Number(input)},source:{kind:'number'}}};}
function derive(writes){const editor=new CellEditor(authored);for(const w of writes)editor.set(w.row,0,content(w.input));const edit=consume(editor.planFinishProjection());authored=edit.cells;
 const old=previous;
 const input={sheets:{[sheetId]:{name:'Sheet1',cells:authored,merges:{}}},names:{},previousCells:previous.cells,previousVolatileFormulas:previous.volatileFormulas,previousSpillAnchors:previous.spillAnchors,previousReadIndex:previous.readIndex,previousDependencies:previous.dependencies,previousPrograms:previous.programs,previousEvaluations:previous.formulaEvaluations,evaluation,changes:{[sheetId]:edit.changes},settings,registry,now:new Date(evaluation.time),createRandomSource:(id,row,col)=>createEvaluationRandom(evaluation.randomSeed,['cell',id,row,col]),limits:DEFAULT_CALCULATION_LIMITS,budget:createCalculationBudget(DEFAULT_CALCULATION_LIMITS),full:false};
 const probe={phases:{},counts:{}};globalThis.__calcProbe=probe;
 const registrationsBefore=globalThis.__ownershipProbe?.registrationCalls;
 const start=performance.now();let end;
 try {previous=prepareCalculation(input);end=performance.now();} finally {globalThis.__calcProbe=undefined;}
 return {ms:end-start,startMs:start,endMs:end,phases:probe.phases,counts:probe.counts,ownershipStalls:probe.ownershipStalls,registrationsBefore,registrationsAfter:globalThis.__ownershipProbe?.registrationCalls,indexUnchanged:previous.readIndex===old.readIndex,dependencyRootUnchanged:previous.dependencies[sheetId]===old.dependencies[sheetId],valueRootUnchanged:previous.cells[sheetId]===old.cells[sheetId],evaluationRootUnchanged:previous.formulaEvaluations[sheetId]===old.formulaEvaluations[sheetId],budgets:Object.fromEntries(['maxFormulaEvaluations','maxExpressionSteps','maxCellReads','maxDependencyEdges','maxMaterializedCells'].map(k=>[k,DEFAULT_CALCULATION_LIMITS[k]-input.budget.remaining(k)]))};}
function read(store,row){const cell=readStoredCell(store,row,0);assert(cell.present);return cell.value;}
derive([{row:0,input:'1'},...Array.from({length:count},(_,i)=>({row:i+1,input:shape.startsWith('fanout')?`=A1+${i+1}`:`=A${i+1}+1`}))]);
for(let row=0;row<=count;row++)assert.equal(read(previous.cells[sheetId],row).value.value,row+1);
const session=new Session();session.connect();
const post=(method)=>new Promise((resolve,reject)=>session.post(method,(error,result)=>error?reject(error):resolve(result)));
const gc=[];const observer=new PerformanceObserver(list=>{for(const entry of list.getEntries())gc.push({startMs:entry.startTime,durationMs:entry.duration,kind:entry.detail.kind});});
observer.observe({entryTypes:['gc']});
await post('Profiler.enable');await post('Profiler.start');
const samples=[];
for(let iteration=0;iteration<warmups+iterations;iteration++){
 step++;evaluation=ownData({time:1700000000000+step,randomSeed:42+step});
 const mid=Math.floor(count/2),input=shape==='fanout'||shape==='chain-source'?String(step+1):shape==='chain-changing'?`=A${mid}+${step%2?2:1}`:(step%2?`=(A${mid})+1`:`=A${mid}+1`);
 const result=derive([{row:shape==='fanout'||shape==='chain-source'?0:mid,input}]);
 for(let row=0;row<=count;row++){
  const expected=shape==='fanout'||shape==='chain-source'?row+step+1:row+1+(shape==='chain-changing'&&step%2&&row>=mid?1:0);
  assert.equal(read(previous.cells[sheetId],row).value.value,expected,'row '+row);
  if(row>0)assert.equal(read(previous.formulaEvaluations[sheetId],row),row<(shape==='fanout'||shape==='chain-source'?1:mid)?initialEvaluation:evaluation);
 }
 assert(result.indexUnchanged);assert(result.dependencyRootUnchanged);
 if(shape==='chain')assert(result.valueRootUnchanged);
 if(iteration>=warmups)samples.push(result);
}
const profile=await post('Profiler.stop');session.disconnect();
await new Promise(resolve=>setTimeout(resolve,10));observer.disconnect();
fs.writeFileSync(process.env.PROBE_PROFILE,JSON.stringify(profile.profile));
for(const sample of samples)sample.gc=gc.filter(event=>event.startMs>=sample.startMs&&event.startMs<sample.endMs);
const sorted=samples.map(x=>x.ms).sort((a,b)=>a-b),mean=samples.reduce((a,b)=>a+b.ms,0)/samples.length;
const output={measuredCommit:process.env.PROBE_COMMIT??'worktree',sourceLabel:process.env.PROBE_LABEL,runtime:process.version,platform:process.platform,arch:process.arch,scope:'isolated prepareCalculation, current-source Node transform; authored editing outside timing; full-result, dependency identity and per-formula replay-stamp guards outside timing; not original Vitest execute benchmark or browser acceptance',shape,count,warmups,iterations,variant:process.env.PROBE_VARIANT??'baseline',summary:{meanMs:mean,medianMs:sorted[Math.floor(sorted.length/2)],minMs:sorted[0],maxMs:sorted.at(-1)},samples};
output.ownershipTotals=globalThis.__ownershipProbe;
if(process.env.PROBE_OUTPUT)fs.writeFileSync(process.env.PROBE_OUTPUT,JSON.stringify(output,null,2)+'\n');
console.log(JSON.stringify({...output,samples:undefined}));
