import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {expect, it} from "vitest";
import {runAuditCase, err, matrix, ErrorType} from "./harness";
import {numberBackend} from "@msheet/core/numeric";
import {createFormulaFunctionRegistry} from "@msheet/formula/function-registry";
import {evaluate} from "@msheet/formula/evaluator";
import {parse} from "@msheet/formula/parser";
import {tokenize} from "@msheet/formula/test-utils/conformity";
import type {EvalContext} from "@msheet/formula/eval-context";
import {FORMULA_FUNCTION_PACK} from "../index";

// Excel 16.114, 2026-10-19: excel-probe.mjs and UI controls. Blank entries
// without retained formulas are rejections, represented here as #VALUE!.
it.each([
  ["=LET(x,2,x*3)", 6],
  ["=LET(x,2,y,x+3,x*y)", 10],
  ["=LET(x,2,LET(x,x+1,x)+x)", 5],
  ["=LET(amount,2,AMOUNT+Amount)", 4],
  ["=LET(x,10,LET(y,x,x,2,y))", 10],
  ["=LET(x,10,LET(x,x+1,x))", 11],
  ["=LET(x,1/0,42)", 42],
  ["=LET(x,missing,IF(FALSE,x,42))",42],
  ["=LET(x,missing,y,x,42)", 42],
  ["=LET(x,1/0,IFERROR(x,7))", 7],
  ["=LET(x,#N/A,y,1/0,y+x)", err(ErrorType.DIV0)],
  ["=LET(x,#N/A,y,1/0,x+y)", err(ErrorType.NA)],
  ["=LET(x,y,y,2,x)", err(ErrorType.NAME)],
  ["=LET(x,x+1,x)", err(ErrorType.NAME)],
  ["=LET(x,2,x)+x", err(ErrorType.NAME)],
  ["=LET(x,,x)", 0], ["=LET(x,2,)", 0],
  ["=LET(c,2,c)", 2], ["=LET(r,2,r)", 2], ["=LET(R1C1,2,R1C1)", 2],
  ["=LET(東京,2,東京)", 2], ["=LET(\\amount,2,\\amount)", 2],
  ["=LET(_x,2,_x)", 2],
  ["=LET(x,2,LAMBDA(y,x+y)(3))", 5],
  ["=LET(f,LAMBDA(x,x+1),f(3))",4],
  ["=LET(f,LAMBDA(x,x+1),g,f,g(3))",4],
  ["=LET(f,LAMBDA(x,x+1),LAMBDA(f,f(3))(2))",err(ErrorType.VALUE)],
  ["=LET(f,LAMBDA(x,x+1),LAMBDA(f,LET(g,f,g(3)))(2))",err(ErrorType.VALUE)],
  ["=LET(x,2,f,LAMBDA(y,x+y),LET(x,20,f(3)))",5],
  ["=LET(x,2,LAMBDA(x,x+1)(3)+x)", 6],
  ["=IF(TRUE,LET(x,2,x*3),0)", 6],
  ["=LET(values,{1,2;3,4},values+values)", matrix([[2,4],[6,8]])],
  ["=LET(values,{1,#N/A;3,4},values)", matrix([[1,err(ErrorType.NA)],[3,4]])],
] as const)("evaluates %s", (formula, expected) => runAuditCase({formula, expected}));

it.each(["=LET()", "=LET(x,2)", "=LET(x,2,y,3)", "=LET(x,2,X,3,x)",
  '=LET("x",2,3)', "=LET(1,2,3)", "=LET(TRUE,2,3)", "=LET(Sheet1!x,2,3)",
  "=LET(A1,2,A1)", "=LET(a.b,2,3)", "=LET(,2,3)",
])("rejects invalid LET arguments: %s", formula => runAuditCase({formula, expected: err(ErrorType.VALUE)}));

it("accepts the UI-confirmed binding and local-name limits", () => {
  const pairs = Array.from({length:126}, (_,i) => `_v_${i},1`).join(",");
  runAuditCase({formula:`=LET(${pairs},_v_125)`, expected:1});
  runAuditCase({formula:`=LET(${pairs},extra,1,extra)`, expected:err(ErrorType.VALUE)});
  const label = "x".repeat(249);
  runAuditCase({formula:`=LET(${label},2,${label})`, expected:2});
  runAuditCase({formula:`=LET(${label}x,2,42)`, expected:err(ErrorType.VALUE)});
});

it("preserves context and resources while reusing a binding value", () => {

  // A host function makes context loss and repeated value execution observable.
  const functionRegistry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK, {functions:[{id:"capture",canonicalName:"CAPTURE",category:"test",impl:(_args,ctx) => {
    ctx.resources?.reserveArray?.(1,1);
    return ctx.numeric.fromNumber(ctx.random!() + ctx.currentCell!.row);
  }}]}]);
  const entropy = [0.25,0.75]; let remaining = 100, allocations = 0;
  const ctx: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), functionRegistry,numeric:numberBackend,currentSheet:"Context",currentCell:{row:4,col:2},
    getCellValue:()=>null,getRangeValues:()=>[[null]],random:()=>entropy.shift()!,
    resources:{step:()=>{if (--remaining < 0) throw Error("limit");},reserveArray:()=>{allocations++;}}};
  const ast = parse(tokenize("LET(x,CAPTURE(),x+x)"),{functionRegistry});
  expect(evaluate(ast,ctx)).toEqual(numberBackend.fromNumber(8.5));
  expect(entropy).toEqual([0.75]); expect(allocations).toBe(1);
  expect(ctx.names).toBeUndefined();
  remaining=5;
  const expensive=parse(tokenize("LET(x,1+2+3+4+5+6+7+8,x)"),{functionRegistry});
  expect(evaluate(expensive,ctx)).toMatchObject({type:ErrorType.VALUE});
});
