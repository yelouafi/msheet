import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {expect, it} from "vitest";
import {runAuditCase, matrix} from "./harness";
import {evaluateResult} from "@msheet/formula/evaluator";
import {parse} from "@msheet/formula/parser";
import {tokenize} from "@msheet/formula/test-utils/conformity";
import {numberBackend} from "@msheet/core/numeric";
import {createFormulaFunctionRegistry} from "@msheet/formula/function-registry";
import {FORMULA_FUNCTION_PACK as textPack} from "../index";
import {FORMULA_FUNCTION_PACK as referencePack} from "@msheet/formula-pack-reference";


// Literal numeric oracles are the PRINTED precision: 14 digits for 3-digit exponents.
// Generated Excel loc/loc2/loc3/loc13/loc14/loc15 probes, 2026-11-04.
const roundTrips = [
  ["2360.87", 2360.87],
  ["2.5", 2.5],
  ["1500000000000000", 1500000000000000],
  ["1E+20", 1e+20],
  ["(0.1+0.2)", 0.3],
  ["-1234567.891", -1234567.891],
  ["(1/3)", 0.333333333333333],
  ["1E-7", 1e-07],
  ["44926", 44926.0],
  ["1000000000000000", 1000000000000000.0],
  ["10000000000000000000", 1e+19],
  ["100000000000000000000", 1e+20],
  ["123456789012345000", 1.23456789012345e+17],
  ["99999999999999900000", 9.99999999999999e+19],
  ["1E+21", 1e+21],
  ["0.00001", 1e-05],
  ["0.000000001", 1e-09],
  ["0.000000000123", 1.23e-10],
  ["0.000000000123456789", 1.23456789e-10],
  ["1234567.12345678", 1234567.12345678],
  ["-1E-20", -1e-20],
  ["2^53", 9007199254740990.0],
  ["0.1", 0.1],
  ["100", 100.0],
  ["1.5E+300", 1.5e+300],
  ["(1/3*100000000000000000000)", 3.33333333333333e+19],
  ["12345678901234.5", 12345678901234.5],
  ["0.00001234", 1.234e-05],
  ["0.0000000001", 1e-10],
  ["0.00000000001", 1e-11],
  ["0.000000000001", 1e-12],
  ["0.0000000000001", 1e-13],
  ["0.00000000000001", 1e-14],
  ["0.000000000000001", 1e-15],
  ["0.0000000000000001", 1e-16],
  ["0.00000000000000001", 1e-17],
  ["0.000000000000000001", 1e-18],
  ["0.0000000000000000001", 1e-19],
  ["1.5E-19", 1.5e-19],
  ["1.23456E-15", 1.23456e-15],
  ["-0.5", -0.5],
  ["100000000000000000000-1", 1e+20],
  ["50000000000000000000", 5e+19],
  ["-0.000000000000000001", -1e-18],
  ["-99999999999999900000", -9.99999999999999e+19],
  ["-0.000000000123456789", -1.23456789e-10],
  ["-10000000000000000000", -1e+19],
  ["0.0000000000000000012", 1.2e-18],
  ["12000000000000000000", 1.2e+19],
  ["123456789012345", 123456789012345.0],
  ["0.123456789012345", 0.123456789012345],
  ["0", 0.0],
  ["1E+100", 1e+100],
  ["1.23456789012345E-100", 1.2345678901235e-100],
  ["1.23456789012345E+25", 1.23456789012345e+25],
  ["1.23456789012345E+100", 1.2345678901235e+100],
  ["-1.23456789012345E+25", -1.23456789012345e+25],
  ["-1.23456789012345E+100", -1.2345678901235e+100],
  ["1.23456789012345E-25", 1.23456789012345e-25],
  ["1.23456789012345E+300", 1.2345678901235e+300],
  ["9.99999999999999E+99", 1e+100],
  ["1.99999999999999E+100", 2e+100],
  ["0.0000123456789012345", 1.23456789012345e-05],
  ["(2/3)", 0.666666666666667],
  ["1.23456789012344E+100", 1.2345678901234e+100],
  ["1/30000", 3.33333333333333e-05],
  ["2/3", 0.666666666666667],
  ["-0", 0.0],
  ["1.2E+20", 1.2e+20],
  ["1.23456789012345E+99", 1.23456789012345e+99]
] as const;
it.each(roundTrips)("round trips %s to its printed precision %s in en-US", (source, expected) => {
  runAuditCase({formula: `((${source})&"")*1`, expected});
});
it.each([
 ['CONCATENATE("v",2360.87)', 'v2360.87'], ['CONCATENATE(0.1)', '0.1'],
 ['CONCAT(1.5E15,1E-7)', '15000000000000000.0000001'],
 ['TEXTJOIN("-",TRUE,2.5,1E-7)', '2.5-0.0000001'],
 ['VALUETOTEXT(2.5)', '2.5'], ['VALUETOTEXT(1E20)', '1E+20'],
 ['ARRAYTOTEXT({2.5,1E20})', '2.5, 1E+20'], ['ARRAYTOTEXT({1E-7,1E20},1)', '{0.0000001,1E+20}'],
 ['LEN(2.5)', 3], ['EXACT(2.5,"2.5")', true], ['FIND(".",2.5)', 2],
 ['SEARCH("0.0000001",1E-7)', 1],
 ['LEN(1E20)', 5], ['LEFT(1E-7,4)', '0.00'], ['SUBSTITUTE(1E20,"E","e")', '1e+20'],
 ['LEN(1.23456789012345E100)', 20], ['LEN(-1.23456789012345E100)', 21],
] as const)("uses Excel numeric text in %s", (formula, expected) => runAuditCase({formula, expected}));
it("lifts text parameters and concatenation with exact array dimensions", () => {
 runAuditCase({formula: 'LEN({1E20,1E-7})', expected: matrix([[5,9]])});
 runAuditCase({formula: 'CONCAT({1E20;1E-7})', expected: '1E+200.0000001'});
});


it("publishes HYPERLINK targets from numeric concatenation and linked numeric labels", () => {
 const functionRegistry = createFormulaFunctionRegistry([textPack, referencePack]);
 const ctx = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), numeric: numberBackend, currentSheet: "S", functionRegistry, getCellValue: () => null, getRangeValues: () => []};
 expect(evaluateResult(parse(tokenize('HYPERLINK("https://example.test/"&1E-7,"link")'), {functionRegistry}), ctx))
   .toEqual({kind: "evaluation", value: "link", hyperlinkTargets: [["https://example.test/0.0000001"]]});
 expect(evaluateResult(parse(tokenize('HYPERLINK("https://example.test",1E20)&""'), {functionRegistry}), ctx))
   .toEqual({kind: "evaluation", value: "1E+20", hyperlinkTargets: [["https://example.test"]]});
 expect(evaluateResult(parse(tokenize('HYPERLINK("https://example.test",{1E20,1E-7})&""'), {functionRegistry}), ctx))
   .toEqual({kind: "evaluation", value: {kind: "array", height: 1, width: 2, values: [["1E+20", "0.0000001"]]},
     hyperlinkTargets: [["https://example.test", "https://example.test"]]});
});

it.each([
 ['CONCATENATE("v",2360.87)','v2360,87'], ['TEXTJOIN("-",TRUE,2.5,1E-7)','2,5-0,0000001'],
 ['VALUETOTEXT(2.5)','2,5'], ['VALUETOTEXT(1.5,1)','1,5'],
 ['ARRAYTOTEXT({2.5,1E20})','2,5; 1E+20'], ['ARRAYTOTEXT({1.5,2;3,4})','1,5; 2; 3; 4'],
 ['ARRAYTOTEXT({1.5,2;3,4},1)','{1,5\\2;3\\4}'], ['ARRAYTOTEXT({1.5,"a";TRUE,4},1)','{1,5\\"a";TRUE\\4}'],
 ['TEXTJOIN(";",TRUE,{1.5,2})','1,5;2'], ['LEN(2.5)',3], ['EXACT(2.5,"2,5")',true], ['FIND(",",2.5)',2],
 ['SEARCH("0,0000001",1E-7)',1], ['LEFT(1E-7,4)','0,00'],
] as const)("loc18 workbook number text and array separators %s",(formula,expected)=>runAuditCase({formula,expected,
 context:{locale:"fr-FR",decimalSeparator:",",thousandsSeparator:"."}}));

it.each([
 ['ARRAYTOTEXT({1.5,2;3,4})','1.5, 2, 3, 4'], ['ARRAYTOTEXT({1.5,2;3,4},1)','{1.5,2;3,4}'],
 ['ARRAYTOTEXT({1.5,"a";TRUE,4},1)','{1.5,"a";TRUE,4}'], ['VALUETOTEXT(1.5,1)','1.5'], ['TEXTJOIN(";",TRUE,{1.5,2})','1.5;2'],
] as const)("en-US loc18 array shape %s",(formula,expected)=>runAuditCase({formula,expected}));

it("uses comma conversion in HYPERLINK targets and linked numeric labels",()=>{
 const functionRegistry=createFormulaFunctionRegistry([textPack,referencePack]);
 const ctx={clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion:resolveValueConversion({locale:'fr-FR',decimalSeparator:',',thousandsSeparator:'.'},numberBackend),numeric:numberBackend,currentSheet:'S',functionRegistry,getCellValue:()=>null,getRangeValues:()=>[]};
 expect(evaluateResult(parse(tokenize('HYPERLINK("https://example.test/"&2.5,2.5)&""'),{functionRegistry}),ctx))
  .toEqual({kind:'evaluation',value:'2,5',hyperlinkTargets:[['https://example.test/2,5']]});
});
