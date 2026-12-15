import {test} from "bun:test";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {exerciseFormulaHyperlinks} from "./workbook-formula-hyperlink-behavior";
import {captureFailure} from "./harness";
for(const width of [1280,900])test(`production HYPERLINK navigation and file reopen (${width}px)`,async()=>{
 const server=await startCompiledWorkbookServer();
 try{
  await using view=new Bun.WebView({width,height:900,backend:{type:'chrome',url:false},dataStore:'ephemeral'});
  try{await exerciseFormulaHyperlinks(view,server.origin);}catch(error){await captureFailure(view,'formula-hyperlink-failure');throw error;}
 }finally{server.server.stop(true);}
},60_000);
