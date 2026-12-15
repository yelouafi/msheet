import {expect,it} from "vitest";
import {normalizeSpreadsheetFormula,serializeSpreadsheetFormula} from "../spreadsheetml-formulas";

// Excel16.114 saved XLSX,2026-10-19: _xlfn.LET(_xlpm.x,2,_xlpm.x*3).
it.each([
  ["LET(x,2,x*3)","_xlfn.LET(_xlpm.x,2,_xlpm.x*3)"],
  ["LET(x,x,y,x+1,LET(x,x+1,x)+y)+x","_xlfn.LET(_xlpm.x,x,_xlpm.y,_xlpm.x+1,_xlfn.LET(_xlpm.x,_xlpm.x+1,_xlpm.x)+_xlpm.y)+x"],
  ['LET(x,{1,2;3,4},IF(TRUE,x,"x,""x"))+x','_xlfn.LET(_xlpm.x,{1,2;3,4},IF(TRUE,_xlpm.x,"x,""x"))+x'],
  ["LET(x,2,x+Sheet1 ! x+'O''Brien'!x+x[[#Headers],[Qty]]+SUM(X:X)+$X$1)","_xlfn.LET(_xlpm.x,2,_xlpm.x+Sheet1 ! x+'O''Brien'!x+x[[#Headers],[Qty]]+SUM(X:X)+$X$1)"],
  ["LET(SUM,2,SUM+SUM(1,2))","_xlfn.LET(_xlpm.SUM,2,_xlpm.SUM+SUM(1,2))"],
  ["LET(e,2,e+1e+2+#N/A)","_xlfn.LET(_xlpm.e,2,_xlpm.e+1e+2+#N/A)"],
  ["LET(東京,2,東京+LET(\\a,3,\\a))","_xlfn.LET(_xlpm.東京,2,_xlpm.東京+_xlfn.LET(_xlpm.\\a,3,_xlpm.\\a))"],
  ["LET(x,2,LAMBDA(x,x+1)(3)+x)","_xlfn.LET(_xlpm.x,2,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(3)+_xlpm.x)"],
  ["_xlpm.foo+Sheet!_xlpm.foo", "_xlpm.foo+Sheet!_xlpm.foo"],
])("converts only scoped local parameters in %s", (source,xml) => {
  expect(serializeSpreadsheetFormula(source)).toBe(xml);
  expect(serializeSpreadsheetFormula(xml)).toBe(xml);
  expect(normalizeSpreadsheetFormula(xml)).toBe(source);
  expect(normalizeSpreadsheetFormula(source)).toBe(source);
});

it("preserves apostrophe-escaped structured-reference brackets and function-like column text",()=>{
  const source="LET(x,2,SUM(Sales['[Low])+Sales[LET(x)]+x)",xml="_xlfn.LET(_xlpm.x,2,SUM(Sales['[Low])+Sales[LET(x)]+_xlpm.x)";
  expect(serializeSpreadsheetFormula(source)).toBe(xml);
  expect(normalizeSpreadsheetFormula(xml)).toBe(source);
});

it("serializes the app's quoted local-name syntax while preserving quoted qualifiers",()=>{
  const source="LET('x',2,'x'+'x'!x)",xml="_xlfn.LET(_xlpm.x,2,_xlpm.x+'x'!x)";
  expect(serializeSpreadsheetFormula(source)).toBe(xml);
  expect(normalizeSpreadsheetFormula(source)).toBe(source);
  expect(normalizeSpreadsheetFormula(xml)).toBe("LET(x,2,x+'x'!x)");
});

it("retains callable spelling in standalone round trips and accepts captured function classification",()=>{
  const xml="_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.f(3))";
  const normalized=normalizeSpreadsheetFormula(xml);
  expect(normalized).toBe("LET(f,LAMBDA(x,x+1),_xlpm.f(3))");
  expect(serializeSpreadsheetFormula(normalized)).toBe(xml);
  const canonical=normalizeSpreadsheetFormula(xml,{canonicalLocalCalls:true});
  expect(canonical).toBe("LET(f,LAMBDA(x,x+1),f(3))");
  expect(serializeSpreadsheetFormula(canonical,{isFunctionName:()=>false})).toBe(xml);
  expect(serializeSpreadsheetFormula("LET(SUM,LAMBDA(x,x+1),SUM(3))",{isFunctionName:name=>name.toUpperCase()==="SUM"})).toBe("_xlfn.LET(_xlpm.SUM,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),SUM(3))");
});
