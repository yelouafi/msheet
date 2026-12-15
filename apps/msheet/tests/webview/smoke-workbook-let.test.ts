import {test} from "bun:test";
import {captureFailure,ensureWebviewTmpDir,origin} from "./harness";
import {exerciseLet} from "./workbook-let-behavior";
test("LET manual entry, dependent recalc, copy/fill, history and native/XLSX reopen",async()=>{
  await ensureWebviewTmpDir();
  await using view=new Bun.WebView({width:1280,height:900,backend:{type:"chrome",url:false},dataStore:"ephemeral"});
  try{await exerciseLet(view,origin);}catch(error){await captureFailure(view,"let");throw error;}
},60_000);
