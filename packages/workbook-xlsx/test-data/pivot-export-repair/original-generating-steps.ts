import {createWorkbookRuntime} from '../../packages/workbook-runtime/src/index.ts';
import {serializeRuntimeXlsxWorkbook} from '../../packages/workbook-xlsx/src/runtime.ts';
const r=createWorkbookRuntime({rows:12,cols:12},()=>{});
async function c(command:any){const out=await r.execute(command);if(out.status!=='committed')throw Error(JSON.stringify(out));}
await c({kind:'cells.write',sheetId:'sheet-1',writes:[{row:0,col:0,input:'Amount'},{row:1,col:0,input:'10'}]});
await c({kind:'pivot.create',name:'Report',sheetId:'sheet-1',anchor:{row:0,col:5},source:{kind:'range',sheetId:'sheet-1',range:{start:{row:0,col:0},end:{row:1,col:0}},fieldIds:['amount'],refreshPolicy:'manual'},definition:{rowFieldIds:[],columnFieldIds:[],filters:[],measures:[{id:'sum',caption:'Total',sourceFieldId:'amount',summarizeBy:'sum'}],style:{styleId:'mediumGreen',showRowHeaders:false,showColumnHeaders:true,bandedRows:true,bandedColumns:true}}});
const out=await serializeRuntimeXlsxWorkbook(r.snapshot().document());
await Bun.write('.tmp/color-theme-review/minimal-fixed-pivot.xlsx',out.bytes);console.log({bytes:out.bytes.byteLength,warnings:out.warnings.map(x=>x.message)});r.dispose();
