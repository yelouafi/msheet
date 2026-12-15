import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {expect,it} from "vitest";
import {runAuditCase,err,ErrorType,matrix} from "./harness";
import {createFormulaFunctionRegistry} from "@msheet/formula/function-registry";
import {evaluateResult} from "@msheet/formula/evaluator";
import {parse} from "@msheet/formula/parser";
import {tokenize} from "@msheet/formula/test-utils/conformity";
import {numberBackend} from "@msheet/core/numeric";
import {FORMULA_FUNCTION_PACK} from "../index";

it.each([
 {locale: 'en-US', decimalSeparator: '.', thousandsSeparator: ',', target: '2.5'},
 {locale: 'fr-FR', decimalSeparator: ',', thousandsSeparator: '.', target: '2,5'},
])('$locale HYPERLINK converts a direct numeric destination with workbook separators', settings => {
 const functionRegistry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]);
 const context = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion(settings, numberBackend),
  functionRegistry, numeric: numberBackend, currentSheet: 'Sheet1',
  getCellValue: () => null, getRangeValues: () => [[null]]};
 expect(evaluateResult(parse(tokenize('HYPERLINK(2.5)'), {functionRegistry}), context))
  .toEqual({kind: 'evaluation', value: {kind: 'number', value: 2.5}, hyperlinkTargets: [[settings.target]]});
});

// Excel 16.114, 2026-10-19: local formula2 probes, isolated unsaved workbooks.
it.each([
 ['=HYPERLINK("https://example.test")','https://example.test'],
 ['=HYPERLINK("https://example.test",)',0],['=HYPERLINK("https://example.test","")',''],
 ['=HYPERLINK("https://example.test",12)',12],['=HYPERLINK("https://example.test",TRUE)',true],
 ['=HYPERLINK("https://example.test",Z1)',0],['=HYPERLINK(12)',12],
 ['=HYPERLINK(,"Label")','Label'],['=HYPERLINK("","Label")','Label'],
 ['=HYPERLINK(#N/A,1/0)',err(ErrorType.NA)],['=HYPERLINK("https://example.test",1/0)',err(ErrorType.DIV0)],
 ['=SUM(HYPERLINK("https://example.test","12"))',12],
 ['=COUNT(HYPERLINK("https://example.test","12"))',1],
 ['=HYPERLINK("https://example.test",{1,2})',matrix([[1,2]])],
 ['=HYPERLINK()',err(ErrorType.VALUE)],['=HYPERLINK(1,2,3)',err(ErrorType.VALUE)],
] as const)("preserves ordinary values for %s",(formula,expected)=>runAuditCase({formula,expected}));

it("evaluates label and target once under the captured context and resources",()=>{
 const functionRegistry=createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]);
 const remaining=['https://example.test/current','Label'];let reads=0,steps=0;
 const context={clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), functionRegistry,numeric:numberBackend,currentSheet:'Source',currentCell:{row:7,col:2},
  resources:{step:()=>{steps++;}},getCellValue:(sheet:string,row:number,col:number)=>{expect([sheet,row,col]).toEqual(['Source',0,reads]);reads++;return remaining.shift()!;},getRangeValues:()=>[[null]]};
 const result=evaluateResult(parse(tokenize('HYPERLINK(A1,B1)'),{functionRegistry}),context);
 expect(result).toEqual({kind:'evaluation',value:'Label',hyperlinkTargets:[['https://example.test/current']]});
 expect(reads).toBe(2);expect(remaining).toEqual([]);expect(steps).toBe(3);
});

it("uses the captured custom implementation after overriding a built-in link function",()=>{
 const builtIn=FORMULA_FUNCTION_PACK.functions.find(definition=>definition.id==='hyperlink')!;
 const custom={...builtIn,impl:()=>numberBackend.fromNumber(42)};
 const functionRegistry=createFormulaFunctionRegistry([{functions:[custom]}]);
 const context={clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), functionRegistry,numeric:numberBackend,currentSheet:'Sheet1',getCellValue:()=>null,getRangeValues:()=>[[null]]};
 expect(functionRegistry.resolveFunctionDefinition('HYPERLINK')?.resultCall).toBeUndefined();
 expect(evaluateResult(parse(tokenize('HYPERLINK("https://example.test","Same")'),{functionRegistry}),context)).toEqual({kind:'evaluation',value:numberBackend.fromNumber(42)});
});
