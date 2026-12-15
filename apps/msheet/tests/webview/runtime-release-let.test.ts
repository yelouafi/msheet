import {test} from "bun:test";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {exerciseLet} from "./workbook-let-behavior";
test("production LET entry, recalc, copy/fill, history and file reopen",async()=>{
  const server=await startCompiledWorkbookServer();
  try{
    await using view=new Bun.WebView({width:1280,height:900,backend:{type:"chrome",url:false},dataStore:"ephemeral"});
    await exerciseLet(view,server.origin);
  }finally{server.server.stop(true);}
},60_000);
