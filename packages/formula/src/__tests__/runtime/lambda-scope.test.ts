import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "../../coercion";
import {expect,it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {createLambdaInvoker} from "../../lambda";
import type {EvalContext} from "../../eval-context";

it("owns lambda arguments over inherited read-only names across invocations",()=>{
  const names=Object.create(null);
  Object.defineProperty(names,"X",{get:()=>numberBackend.fromNumber(2)});
  const ctx:EvalContext={clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), names,numeric:numberBackend,currentSheet:"Sheet1",getCellValue:()=>null,getRangeValues:()=>[[null]]};
  const definition={params:["X"],body:{type:"name" as const,name:"x",span:{start:0,end:1}}};
  const invoke=createLambdaInvoker(definition,ctx,(_node,local)=>local.names!.X!);
  expect(invoke([numberBackend.fromNumber(3)])).toEqual(numberBackend.fromNumber(3));
  expect(invoke([null])).toBeNull();
  expect(invoke([numberBackend.fromNumber(4)])).toEqual(numberBackend.fromNumber(4));
  expect(ctx.names!.X).toEqual(numberBackend.fromNumber(2));
});

it("masks callable names for parameters across invocations while retaining qualified lookup",()=>{
  const outer={node:{type:"number" as const,literal:"42",span:{start:0,end:2}}};
  const ctx:EvalContext={clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), numeric:numberBackend,currentSheet:"Sheet1",getCellValue:()=>null,getRangeValues:()=>[[null]],
    resolveDefinedNameExpression(){expect(this).toBe(ctx);return outer;}};
  const definition={params:["F"],body:{type:"name" as const,name:"f",span:{start:0,end:1}}};
  const invoke=createLambdaInvoker(definition,ctx,(_node,local)=>{
    expect(local.resolveDefinedNameExpression!("f")?.node).toEqual(definition.body);
    expect(local.resolveDefinedNameExpression!("f","Sheet1")).toBe(outer);
    expect(local.resolveDefinedNameExpression!("other")).toBe(outer);
    return local.names!.F!;
  });
  expect(invoke([numberBackend.fromNumber(2)])).toEqual(numberBackend.fromNumber(2));
  expect(invoke([null])).toBeNull();
});
