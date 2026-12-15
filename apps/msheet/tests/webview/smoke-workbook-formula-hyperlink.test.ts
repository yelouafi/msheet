import {test} from "bun:test";
import {origin,captureFailure,ensureWebviewTmpDir} from "./harness";
import {exerciseFormulaHyperlinks} from "./workbook-formula-hyperlink-behavior";
test('HYPERLINK click, recalc, copy/fill, history and native/XLSX reopen',async()=>{
 await ensureWebviewTmpDir();await using view=new Bun.WebView({width:1280,height:900,backend:{type:'chrome',url:false},dataStore:'ephemeral'});
 try{await exerciseFormulaHyperlinks(view,origin);}catch(error){await captureFailure(view,'formula-hyperlink-failure');throw error;}
},60_000);
